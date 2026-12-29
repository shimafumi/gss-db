/**
 * 索引を書く（ADR 0022）。索引のシートの形は indexSheet.js。
 *
 * - 行を足すとき・消すとき・索引の列を変えない更新では、索引を書かない（足した行は「まだ索引に無い行」として、読むたびに読まれる）。
 * - まだ索引に無い行が GSSDB_INDEX_TAIL_ROWS 行たまったら、行を足したあとに、まとめて索引に入れる（gssdb_flushIndex_）。
 * - 索引の列を変える更新は、行と同じ 1 回で、新しい値の項目を足す（gssdb_moveRequests_）。前の値の項目は残す（読むときに外す）。
 * - ページは読んでから書き換えるので、索引を書くところは、どれも全員共通のスクリプトのロックの中で行う。
 */

/** まとめて索引に入れるときの、ロックを待つ時間（ミリ秒）。取れなければ、次に足すときに入れる（利用者を待たせない） */
const GSSDB_INDEX_LOCK_MS = 1000;

/** 索引を作り直すとき、1 回で書くページの数（1 回の量が大きくなりすぎないように） */
const GSSDB_INDEX_BUILD_PAGES = 100;

/** ロックの外で、索引の列を変える書き込みだと分かったときの印（gssdb_withIndexLock_ が、ロックの中でやり直す） */
const gssdb_indexLockNeeded_ = Object.freeze({ message: "索引の列を変える更新には、スクリプトのロックが要ります" });

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ leaf: GssdbTable, col: GssdbColumn, entry: GssdbIndexEntry }} GssdbIndexItem 索引に足す項目
 */

/**
 * 索引の列を変えるかもしれない更新を行う。changes に索引の列があれば、はじめからスクリプトのロックの中で行う。
 * 関数の changes・定義の onUpdate が索引の列を変えるときは、書く前に分かったところで、ロックの中で始めからやり直す
 * （changes の関数・guard・onUpdate が 2 回呼ばれることがある）
 * @template T
 * @param {{ table: GssdbAnyTable, changes: any[] }[]} items
 * @param {() => T} run
 * @return {T}
 */
function gssdb_withIndexLock_(items, run) {
  const certain = items.some(({ table, changes }) => table.indexes_.length
    && changes.some((c) => c && typeof c === "object" && table.indexes_.some((col) => col.key in c)));
  if (certain) return gssdbWithScriptLock_(run);
  try {
    return run();
  } catch (e) {
    if (e !== gssdb_indexLockNeeded_) throw e;
    return gssdbWithScriptLock_(run);
  }
}

/**
 * 更新で、索引に足す項目（索引の列の値が変わったものだけ。空にしたとき・消す行は要らない）
 * @param {GssdbTable} leaf
 * @param {GssdbRecord} before
 * @param {GssdbRecord} after
 * @param {number} row
 * @return {GssdbIndexItem[]}
 */
function gssdb_indexMoves_(leaf, before, after, row) {
  if (after[GSSDB_DELETED_KEY] === true) return [];
  return leaf.indexes_.flatMap((col) => {
    const key = gssdb_indexKey_(after[col.key]);
    return key === null || key === gssdb_indexKey_(before[col.key]) ? [] : [{ leaf, col, entry: [key, row, after.id] }];
  });
}

/**
 * 索引の列を変える更新の、索引を書くリクエスト（ページを読む 1 回。案内がキャッシュに無ければ 2 回）。
 * まだ索引に無い行の分は、書かなくてよい。それでもロックは要る（まとめて索引に入れる処理が、前の値で入れないように）
 * @param {GssdbIndexItem[]} items
 * @return {any[]}
 */
function gssdb_moveRequests_(items) {
  if (!items.length) return [];
  if (gssdb_lockDepth_.script === 0) throw gssdb_indexLockNeeded_;
  const lookups = gssdb_pagesForItems_(items);
  // ページが読めない（壊れている）まま行だけを書くと、新しい値で探したときに見つからない。記録を消して、索引を使わせない
  const broken = [...new Set(lookups.filter((l) => l.mode === "broken").map((l) => l.leaf))];
  if (broken.length) gssdb_loadGuides_(broken, []);
  const requests = broken.filter((leaf) => leaf.guide_.stateRow)
    .map((leaf) => gssdb_indexCellsRequest_(leaf, leaf.guide_.stateRow, 0, GSSDB_INDEX_HEADERS.map(() => "")));
  const usable = lookups.filter((l) => !broken.includes(l.leaf));
  return [...requests, ...gssdb_entryRequests_(usable, items.filter(({ leaf, entry }) => leaf.state_ && entry[1] <= leaf.state_.lastRow))];
}

/**
 * 項目を入れるページを読む（表・列ごとに 1 つの lookup）
 * @param {GssdbIndexItem[]} items
 * @return {GssdbLookup[]}
 */
function gssdb_pagesForItems_(items) {
  /** @type {GssdbLookup[]} */
  const lookups = [];
  for (const { leaf, col, entry } of items) {
    let lookup = lookups.find((l) => l.leaf === leaf && l.col === col);
    if (!lookup) {
      lookup = gssdb_newLookup_(leaf, col, [], false);
      lookups.push(lookup);
    }
    lookup.spans.push(gssdb_indexSpan_(entry[0], entry[0]));
  }
  gssdb_loadPages_(lookups, []);
  return lookups;
}

/**
 * ページに項目を入れるリクエスト（変わるページだけ。長くなれば分けて、後ろを索引のシートの最後に足す）
 * @param {GssdbLookup[]} lookups ready のもの（gssdb_pagesForItems_ の結果）
 * @param {GssdbIndexItem[]} items
 * @return {any[]}
 */
function gssdb_entryRequests_(lookups, items) {
  /** @type {any[]} */
  const requests = [];
  /** @type {Map<number, { leaf: GssdbTable, rows: any[][] }>} 索引のシートの番号 → 最後に足すページ */
  const added = new Map();
  for (const { leaf, col, pages } of lookups) {
    /** @type {Set<GssdbIndexPage>} */
    const changed = new Set();
    for (const { entry } of items.filter((item) => item.leaf === leaf && item.col === col)) {
      const [key, row, id] = entry;
      const own = pages.filter((p) => gssdb_pageOverlaps_(p, { low: key, high: key }));
      // 前にこの値だったことがあれば、同じ項目が残っている
      if (own.some((p) => p.entries.some((e) => e[0] === key && e[1] === row && String(e[2]) === String(id)))) continue;
      const page = own[own.length - 1];
      page.entries.push(entry);
      changed.add(page);
    }
    for (const page of changed) {
      const [head, ...rest] = gssdb_splitPage_({ from: page.from, to: page.to, entries: gssdb_sortEntries_(page.entries) });
      requests.push(gssdb_indexCellsRequest_(leaf, page.row, 2, gssdb_pageRow_("", "", head).slice(2)));
      if (!rest.length) continue;
      const sheetId = leaf.indexSheet_().getSheetId();
      if (!added.has(sheetId)) added.set(sheetId, { leaf, rows: [] });
      added.get(sheetId).rows.push(...rest.map((p) => gssdb_pageRow_(leaf.def.sheetName, col.name, p)));
      gssdb_forgetGuides_([leaf]);
    }
  }
  for (const [sheetId, { rows }] of added) requests.push(gssdb_appendCellsRequest_(sheetId, rows));
  return requests;
}

/**
 * 索引のシートの 1 行の、startColumn（0 始まり）からのセルを書くリクエスト
 * @param {GssdbTable} leaf
 * @param {number} row
 * @param {number} startColumn
 * @param {any[]} values "" は空にする
 */
function gssdb_indexCellsRequest_(leaf, row, startColumn, values) {
  return { updateCells: {
    range: { sheetId: leaf.indexSheet_().getSheetId(), startRowIndex: row - 1, endRowIndex: row,
      startColumnIndex: startColumn, endColumnIndex: startColumn + values.length },
    rows: [{ values: values.map(gssdb_toCellData_) }],
    fields: "userEnteredValue",
  } };
}

// ---------- 行を足したあと ----------

/**
 * insertMany で行を足したあとの、索引の手入れ。行はもう書けているので、失敗しても Error にしない（console.warn だけ）
 * @param {GssdbTable} leaf
 * @param {GssdbRecord[]} records 足した行（_row が続いているもの）
 */
function gssdb_afterAppend_(leaf, records) {
  const { state_: state } = leaf;
  if (!leaf.indexes_.length || !state) return;
  const last = records[records.length - 1]._row;
  if (records[0]._row > state.lastRow) {
    gssdb_flushIfLong_(leaf, state.lastRow, last);
    return;
  }
  // Values.append は、途中に空の行（人が中身を消した行など）があると、そこに書く。索引に載せた範囲の中なので、毎回読む行には入らない
  try {
    gssdbWithScriptLock_(() => {
      const items = records.flatMap((r) => gssdb_indexMoves_(leaf, {}, r, r._row));
      gssdb_batchUpdate_("insertMany", [leaf], [leaf.spreadsheetId_()], gssdb_moveRequests_(items));
    });
  } catch (e) {
    console.warn(`表「${leaf.def.sheetName}」の途中の空の行に足した行を、索引に入れられませんでした。${gssdb_rebuildHint_(leaf.dbDef_)}（${e.message}）`);
  }
}

/**
 * まだ索引に無い行がたまっていれば、索引に入れる。行はもう書けているので、失敗しても Error にしない（次に足すときに入れる）。
 * 最後の行の記録を読んでいなければ、行番号が GSSDB_INDEX_TAIL_ROWS の倍数をまたいだときだけ、記録を読んで確かめる
 * @param {GssdbTable} leaf
 * @param {number|null} before 足す前の最後の行（分からなければ null で、何もしない）
 * @param {number} last 足したあとの最後の行
 */
function gssdb_flushIfLong_(leaf, before, last) {
  if (!leaf.indexes_.length || before === null) return;
  try {
    if (!leaf.state_) {
      if (Math.floor(before / GSSDB_INDEX_TAIL_ROWS) === Math.floor(last / GSSDB_INDEX_TAIL_ROWS)) return;
      gssdb_loadHeaders_([leaf], { withState: true });
    }
    if (leaf.state_ && last - leaf.state_.lastRow >= GSSDB_INDEX_TAIL_ROWS) gssdb_flushIndex_(leaf);
  } catch (e) {
    console.warn(`表「${leaf.def.sheetName}」の行を、まだ索引に入れられませんでした（次に足すときに入れます）: ${e.message}`);
  }
}

/**
 * まだ索引に無い行を、まとめて索引に入れる（読み込み 2 回・書き込み 1 回。案内がキャッシュに無ければ読み込みが 1 回増える）。
 * ロックが取れなければ何もしない
 * @param {GssdbTable} leaf 最後の行の記録（state_）を読んでおくこと
 */
function gssdb_flushIndex_(leaf) {
  const flush = () => {
    const top = Math.max(leaf.state_.lastRow, 2);
    gssdb_loadGuides_([leaf], []);
    if (!leaf.guide_.stateRow) return;
    /** @type {any[][]} */
    let rows = [];
    // 記録は、ロックを待つ間にほかの人が進めていることがあるので、読み直す
    gssdb_runJobs_([gssdb_stateJob_(leaf), { table: leaf, ranges: [leaf.rangeName_(`A${top}:${leaf.lastColumn_()}`)], store: (got) => { rows = got[0]; } }]);
    const { state_: state } = leaf;
    if (!state) return;
    const layout = leaf.layout_();
    const idAt = (/** @type {number} */ row) => (rows[row - top] || [])[layout.id] ?? "";
    const last = top + rows.length - 1;
    // 索引が今のシートと合っていなければ、足さない（読むときに気づいて、索引の作り直しを案内する）
    if (last <= state.lastRow || state.lastRow < top - 1 || (state.lastRow >= 2 && String(idAt(state.lastRow)) !== state.lastId)) return;
    const items = gssdb_indexItemsOf_(leaf, rows.map((cells, i) => ({ row: top + i, cells })).filter(({ row }) => row > state.lastRow));
    const lookups = gssdb_pagesForItems_(items);
    // 記録だけを進めると、読めなかったページの値を読み落とすので、1 つでも読めなければやめる
    if (lookups.some((l) => l.mode !== "ready")) return;
    gssdb_batchUpdate_("索引", [leaf], [leaf.spreadsheetId_()], [...gssdb_entryRequests_(lookups, items),
      gssdb_indexCellsRequest_(leaf, state.row, 0, gssdb_stateRow_(leaf.def.sheetName, last, idAt(last)))]);
    leaf.state_ = { row: state.row, lastRow: last, lastId: String(idAt(last)) };
  };
  try {
    gssdbWithScriptLock_(flush, GSSDB_INDEX_LOCK_MS);
  } catch (e) {
    if (!(e instanceof GssdbError)) throw e;
  }
}

/**
 * データの行（削除の行を含む。人が削除の列を戻すことがあるため）の、索引の項目
 * @param {GssdbTable} leaf
 * @param {{ row: number, cells: any[] }[]} rows
 * @return {GssdbIndexItem[]}
 */
function gssdb_indexItemsOf_(leaf, rows) {
  const layout = leaf.layout_();
  return rows.flatMap(({ row, cells }) => leaf.indexes_.flatMap((col) => {
    const key = gssdb_indexKey_(gssdb_fromCell_(col, (cells || [])[layout[col.key]]));
    return key === null ? [] : [{ leaf, col, entry: [key, row, (cells || [])[layout.id] ?? ""] }];
  }));
}

// ---------- 作り直す ----------

/**
 * 索引のシートから、この表の行を消す（索引を使わせない）。スクリプトのロックの中で呼ぶ
 * @param {GssdbTable} leaf
 */
function gssdb_dropIndex_(leaf) {
  leaf.indexSheet_();
  const names = leaf.batchGet_([`${leaf.indexRangeName_()}!A2:A`])[0];
  const requests = names.flatMap(([name] = [], i) => (name === leaf.def.sheetName
    ? [gssdb_indexCellsRequest_(leaf, i + 2, 0, GSSDB_INDEX_HEADERS.map(() => ""))] : []));
  if (requests.length) gssdb_batchUpdate_("索引", [leaf], [leaf.spreadsheetId_()], requests);
  leaf.state_ = null;
  gssdb_forgetGuides_([leaf]);
}

/**
 * 今ある全部の行から、この表の索引を作る（索引のシートの最後に足す。前の行は消しておくこと）。スクリプトのロックの中で呼ぶ
 * @param {GssdbTable} leaf
 * @return {string} 結果の行
 */
function gssdb_buildIndex_(leaf) {
  const { sheetName } = leaf.def;
  const values = leaf.batchGet_([leaf.rangeName_()])[0];
  leaf.loadHeader_(values[0] || []);
  const layout = leaf.layout_();
  const items = gssdb_indexItemsOf_(leaf, values.slice(1).map((cells, i) => ({ row: i + 2, cells })));
  const pages = leaf.indexes_.flatMap((col) => gssdb_splitPage_({ from: null, to: null,
    entries: gssdb_sortEntries_(items.filter((item) => item.col === col).map(({ entry }) => entry)) }).map((page) => gssdb_pageRow_(sheetName, col.name, page)));
  const last = Math.max(values.length, 1);
  // 記録は最後に書く（途中で失敗しても、記録の無い索引は使われない）
  const rows = [...pages, gssdb_stateRow_(sheetName, last, last >= 2 ? (values[last - 1] || [])[layout.id] ?? "" : "")];
  for (let i = 0; i < rows.length; i += GSSDB_INDEX_BUILD_PAGES) {
    gssdb_batchUpdate_("索引", [leaf], [leaf.spreadsheetId_()],
      [gssdb_appendCellsRequest_(leaf.indexSheet_().getSheetId(), rows.slice(i, i + GSSDB_INDEX_BUILD_PAGES))]);
  }
  leaf.state_ = null;
  gssdb_forgetGuides_([leaf]);
  return `${gssdb_indexSheetName_(leaf.dbDef_)}: ${sheetName} の索引を作り直しました（${last - 1} 行）`;
}
