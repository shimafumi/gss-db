/**
 * 索引で行を読む（readRange・readBy・ID で探すとき）。索引のシートの形は indexSheet.js。
 *
 * 1. 案内を読む（キャッシュにあれば省く）。
 * 2. 値に当たるページと、最後の行の記録を読む。
 * 3. ページに載っている行と、索引に載せた最後の行から下（まだ索引に無い行）を読む。
 * それぞれの回は、いくつの表・区画でも、同じスプレッドシートなら 1 回にまとめる。
 *
 * - 2 で読んだページの from・to が、探す値を覆っていなければ、案内が古い。案内から 1 回だけ読み直す。
 * - 3 で読んだ行の ID が索引と違えば、行が動いている（人が行を消した・並べ替えたなど）。索引を使わずに読む（欠けた結果は返さない）。
 * - 索引には、値が変わる前の項目・消した行の項目が残っている。読んだ行の値で確かめて、外す。
 * - 区画を移った行は、必ず行き先の区画の「まだ索引に無い行」に足されるので、2 と 3 の間に移っても、3 で見つかる。
 * - 読んだ行は、表の seen_（ID → 行）と indexReads_（範囲ごと）に入れ、全部を読んだ records_ とは分けて持つ。その表に書いたら捨てる。
 */

/** 索引のページを 1 つの範囲にまとめて読む間隔（ページは 1 行が長いので、間のページは読まない） */
const GSSDB_INDEX_GAP_ROWS = 0;

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ leaf: GssdbTable, col: GssdbColumn, spans: GssdbIndexSpan[], wide: boolean, mode: "wait"|"ready"|"full"|"broken",
 *   state: GssdbIndexState|null, pages: GssdbIndexPage[], cells: Map<number, any[]> }} GssdbLookup
 *   1 つのシートの、1 つの列の索引を引くもの。wide: 表の多くを読むことになるときは、索引を使わずに全部を読む。
 *   mode: ready なら、state・pages（値に当たるページ）が入っている。full は、代わりに表の全部を読んだ。broken は、索引が使えない。
 *   cells: 読んだ行（行番号 → 値）
 */

/**
 * @param {GssdbTable} leaf 索引のある表
 * @param {GssdbColumn} col 索引の列
 * @param {GssdbIndexSpan[]} spans
 * @param {boolean} wide
 * @return {GssdbLookup}
 */
function gssdb_newLookup_(leaf, col, spans, wide) {
  return { leaf, col, spans, wide, mode: "wait", state: null, pages: [], cells: new Map() };
}

/**
 * 案内を読む（A〜D 列）
 * @param {GssdbTable} leaf
 * @return {GssdbReadJob}
 */
function gssdb_guideJob_(leaf) {
  return { table: leaf, ranges: [`${leaf.indexRangeName_()}!A2:D`],
    store: (got) => { leaf.guide_ = gssdb_parseGuide_(leaf.def.sheetName, got[0]); } };
}

/**
 * 最後の行の記録を読む（案内を読んでおくこと。違う行だったら state_ は null）
 * @param {GssdbTable} leaf
 * @param {string} [sheet] 索引のシートの名前（A1 表記）。省くと、シートがあるかを確かめる（無ければ GssdbError）
 * @return {GssdbReadJob}
 */
function gssdb_stateJob_(leaf, sheet = leaf.indexRangeName_()) {
  const row = leaf.guide_.stateRow;
  return { table: leaf, ranges: [`${sheet}!A${row}:E${row}`],
    store: (got) => { leaf.state_ = gssdb_parseState_(leaf.def.sheetName, row, got[0][0]); } };
}

/**
 * jobs と、案内（読んでいない・キャッシュに無い表だけ）を、1 回で読む。読むものが無ければ呼ばない
 * @param {GssdbTable[]} leaves
 * @param {GssdbReadJob[]} jobs
 */
function gssdb_loadGuides_(leaves, jobs) {
  const need = gssdb_useCachedGuides_([...new Set(leaves)]);
  gssdb_runJobs_([...jobs, ...need.map(gssdb_guideJob_)]);
  gssdb_saveGuides_(need);
}

/**
 * 索引の案内とページを読む（案内がキャッシュにあれば 1 回、無ければ 2 回）。見出し（読んでいなければ）・jobs・preload の表も、最初の回で読む。
 * 結果は lookups の mode・state・pages に入る
 * @param {GssdbLookup[]} lookups
 * @param {GssdbReadJob[]} jobs
 * @param {GssdbPreload[]} [preload]
 */
function gssdb_loadPages_(lookups, jobs, preload = []) {
  let rest = jobs;
  // 2 回目は、案内が古かったときのやり直し
  for (let attempt = 0; attempt < 2; attempt++) {
    const waiting = lookups.filter((l) => l.mode === "wait");
    if (!waiting.length) break;
    const leaves = [...new Set(waiting.map((l) => l.leaf))];
    const noGuide = gssdb_useCachedGuides_(leaves);
    if (noGuide.length) {
      gssdb_runJobs_([...rest, ...gssdb_missingHeaderJobs_(leaves), ...noGuide.map(gssdb_guideJob_)], preload);
      rest = [];
      gssdb_saveGuides_(noGuide);
    }
    const usable = waiting.filter((l) => l.leaf.guide_.stateRow && l.leaf.guide_.columns[l.col.name]);
    const full = usable.filter(gssdb_isWide_);
    const reading = usable.filter((l) => !full.includes(l));
    try {
      gssdb_runJobs_([...rest, ...gssdb_missingHeaderJobs_(leaves), ...[...new Set(full.map((l) => l.leaf))].map(gssdb_fullJob_),
        ...gssdb_pageJobs_(reading)], preload);
      rest = [];
      full.forEach((l) => { l.mode = "full"; });
    } catch (e) {
      // キャッシュの案内が古く、ページの行が索引のシートの行数より下にあるとき（索引のシートを作り直したなど）
      if (!gssdb_isGridLimitError_(e)) throw e;
    }
    const failed = lookups.filter((l) => l.mode === "wait");
    gssdb_forgetGuides_([...new Set(failed.map((l) => l.leaf))]);
    // シートから読んだばかりの案内で合わなければ、読み直しても同じ
    failed.filter((l) => noGuide.includes(l.leaf)).forEach((l) => { l.mode = "broken"; });
  }
  if (rest.length || !lookups.length) gssdb_runJobs_(rest, preload);
  lookups.filter((l) => l.mode === "wait").forEach((l) => { l.mode = "broken"; });
}

/**
 * 見出しを読んでいない表の見出しを読むもの
 * @param {GssdbTable[]} leaves
 * @return {GssdbReadJob[]}
 */
function gssdb_missingHeaderJobs_(leaves) {
  return leaves.filter((leaf) => !leaf.hasLayout_()).map(gssdb_headerJob_);
}

/**
 * 値に当たるページ（案内による）
 * @param {GssdbLookup} lookup
 */
function gssdb_wantedPages_({ leaf, col, spans }) {
  return leaf.guide_.columns[col.name].filter((p) => spans.some((span) => gssdb_pageOverlaps_(p, span)));
}

/**
 * 表の多くを読むことになるか（ページの半分より多くに当たる。索引を通すと、ページの分だけ読む量が増える）
 * @param {GssdbLookup} lookup
 */
function gssdb_isWide_(lookup) {
  const wanted = gssdb_wantedPages_(lookup).length;
  return lookup.wide && wanted > 2 && wanted * 2 > lookup.leaf.guide_.columns[lookup.col.name].length;
}

/**
 * 値に当たるページと、最後の行の記録を読むもの。合っていれば mode を ready にする
 * @param {GssdbLookup[]} lookups
 * @return {GssdbReadJob[]}
 */
function gssdb_pageJobs_(lookups) {
  const rowsOf = lookups.map((l) => [...new Set([l.leaf.guide_.stateRow, ...gssdb_wantedPages_(l).map((p) => p.row)])].sort((a, b) => a - b));
  const reads = gssdb_mergeRows_(lookups.map((l, i) => ({ rows: rowsOf[i],
    rangeOf: (top, bottom) => `${l.leaf.indexRangeName_()}!A${top}:E${bottom}` })), GSSDB_INDEX_GAP_ROWS);
  return lookups.map((l, i) => ({ table: l.leaf, ranges: reads[i].ranges, store: (got) => {
    const { sheetName } = l.leaf.def;
    const cellsOf = new Map(reads[i].tops.flatMap((top, k) => got[k].map((cells, n) => /** @type {[number, any[]]} */ ([top + n, cells]))));
    const state = gssdb_parseState_(sheetName, l.leaf.guide_.stateRow, cellsOf.get(l.leaf.guide_.stateRow));
    const pages = rowsOf[i].filter((row) => row !== l.leaf.guide_.stateRow).map((row) => gssdb_parsePage_(sheetName, l.col.name, row, cellsOf.get(row)));
    if (!state || pages.some((p) => !p)) return;
    gssdb_sortPages_(pages);
    if (!l.spans.every((span) => gssdb_pagesCover_(pages, span))) return;
    Object.assign(l, { state, pages, mode: "ready" });
    l.leaf.state_ = state;
  } }));
}

/**
 * 探す値の、索引の項目
 * @param {GssdbLookup} lookup
 * @return {GssdbIndexEntry[]}
 */
function gssdb_lookupEntries_({ pages, spans }) {
  return pages.flatMap((p) => p.entries).filter(([key]) => gssdb_inSpans_(key, spans));
}

/**
 * 読んだ行（lookup.cells）で索引を確かめ、合っていれば表に入れる。合わなければ mode を broken にする
 * @param {GssdbLookup} lookup
 */
function gssdb_settleLookup_(lookup) {
  const { leaf, col, spans, state, cells } = lookup;
  const layout = leaf.layout_();
  const idAt = (/** @type {number} */ row) => String((cells.get(row) || [])[layout.id] ?? "");
  // 索引に載せた最後の行が動いていなければ、その上で行を消す・入れることは起きていない（並べ替えは、当たった行の ID で分かる）
  if ((state.lastRow >= 2 && idAt(state.lastRow) !== state.lastId)
    || gssdb_lookupEntries_(lookup).some(([, row, id]) => idAt(row) !== String(id ?? ""))) {
    lookup.mode = "broken";
    return;
  }
  /** @type {GssdbRecord[]} */
  const records = [];
  [...cells].sort(([a], [b]) => a - b).forEach(([row, values]) => {
    if (gssdb_isBlankRow_(values)) return;
    const record = leaf.fromApiRow_(values, layout, row);
    leaf.remember_(record);
    if (record[GSSDB_DELETED_KEY] !== true && gssdb_inSpans_(gssdb_indexKey_(record[col.key]), spans)) records.push(record);
  });
  leaf.lastRow_ = Math.max(state.lastRow, ...cells.keys());
  leaf.indexReads_.push({ key: col.key, spans, records });
}

/**
 * 索引で読み、使えなかった表（索引が合わない）は、console.warn を出して全部を読む。
 * 終わると、どの lookup の表も、全部を読んだ（isLoaded_）か、coveredRead_ で行を受け取れる
 * @param {GssdbLookup[]} lookups
 * @param {GssdbPreload[]} [preload] 最初の回と同じリクエストで読む表・行
 */
function gssdb_runLookups_(lookups, preload = []) {
  gssdb_loadPages_(lookups, [], preload);
  gssdb_readHits_([], lookups);
  gssdb_loadBroken_(lookups);
}

/**
 * 索引が使えなかった表の全部を読む
 * @param {GssdbLookup[]} lookups
 */
function gssdb_loadBroken_(lookups) {
  const leaves = [...new Set(lookups.filter((l) => l.mode === "broken").map((l) => l.leaf))].filter((leaf) => !leaf.isLoaded_());
  gssdb_warnBroken_(leaves);
  gssdb_runJobs_(leaves.map(gssdb_fullJob_));
}

/**
 * @param {GssdbTable[]} leaves
 */
function gssdb_warnBroken_(leaves) {
  leaves.forEach((leaf) => console.warn(`表「${leaf.def.sheetName}」の索引が、今のシートと合いません（索引を足したあとに DB の準備をしていない・`
    + `人が行を消した・並べ替えたなど）。索引を使わずに読みます。${gssdb_rebuildHint_(leaf.dbDef_)}`));
}

/**
 * column の値が from 以上・to 未満の行を含む行を読む（readRange。1 つのシートの表と、区画の表の区画）。
 * column に索引があり、from・to のどちらかがあれば索引で、そうでなければ全部を読む。preload の表も同じリクエストで読む
 * @param {GssdbTable[]} leaves
 * @param {string} column
 * @param {any} from
 * @param {any} to
 * @param {GssdbAnyTable[]} preload
 * @return {GssdbRecord[]} 範囲の外の行も入っていることがある（gssdb_pickRange_ で絞る）
 */
function gssdb_rangeRecords_(leaves, column, from, to, preload) {
  const given = (/** @type {any} */ v) => v !== undefined && v !== null && v !== "";
  const col = leaves.length ? leaves[0].indexes_.find((c) => c.key === column) : undefined;
  if (!col || (!given(from) && !given(to))) {
    gssdbLoad_([...leaves, ...preload]);
    return leaves.flatMap((leaf) => leaf.records_);
  }
  const spans = [gssdb_indexSpan_(gssdb_indexKey_(from), gssdb_indexKey_(to))];
  const lookups = leaves.filter((leaf) => !leaf.coveredRead_(column, spans)).map((leaf) => gssdb_newLookup_(leaf, col, spans, true));
  if (lookups.length) {
    gssdb_runLookups_(lookups, preload);
  } else {
    gssdb_loadMissing_(preload);
  }
  return leaves.flatMap((leaf) => leaf.coveredRead_(column, spans));
}

/**
 * ID ごとに、ID の索引で行を探す（索引のある表）。案内がキャッシュにあれば 2 回、無ければ 3 回（同じスプレッドシートなら）
 * @param {{ id: string|number, tables: GssdbTable[] }[]} items tables: 探す表（区画の表は、探す区画）
 * @param {GssdbPreload[]} [preload] 最初の回と同じリクエストで読む表・行
 * @return {{ found: ({ table: GssdbTable, row: number, cells: any[], deleted: boolean }|null)[], sure: boolean }}
 *   found: items と同じ順。見つからなければ null。deleted: 削除の行だけが見つかった（区画の表では、ほかの区画に移っていることがある）。
 *   sure: どの表の索引も使えたか（使えていれば、見つからない ID の行は無い）
 */
function gssdb_findByIds_(items, preload = []) {
  const lookups = [...new Set(items.flatMap((it) => it.tables))].map((table) => gssdb_newLookup_(table, table.idColumn_,
    items.filter((it) => it.tables.includes(table)).flatMap(({ id }) => gssdb_idSpans_(table, id)), false));
  gssdb_loadPages_(lookups, [], preload);
  gssdb_readHits_([], lookups);
  gssdb_warnBroken_(lookups.filter((l) => l.mode === "broken").map((l) => l.leaf));
  const found = items.map(({ id, tables }) => {
    /** @type {{ table: GssdbTable, row: number, cells: any[], deleted: boolean }[]} */
    const hits = lookups.filter((l) => l.mode === "ready" && tables.includes(l.leaf)).flatMap(({ leaf, cells }) => {
      const layout = leaf.layout_();
      return [...cells].filter(([, values]) => String(values[layout.id] ?? "") === String(id)).sort(([a], [b]) => a - b)
        .map(([row, values]) => ({ table: leaf, row, cells: values, deleted: leaf.isDeletedCell_(values[layout[GSSDB_DELETED_KEY]]) }));
    });
    return hits.find((hit) => !hit.deleted) || hits[0] || null;
  });
  return { found, sure: lookups.every((l) => l.mode === "ready") };
}

/**
 * ID を探す値の範囲。画面から来た ID は、数値の列でも文字のことがある
 * @param {GssdbTable} table
 * @param {string|number} id
 * @return {GssdbIndexSpan[]}
 */
function gssdb_idSpans_(table, id) {
  const key = table.idColumn_.base === "number" ? Number(id) : String(id);
  if (key === "" || (typeof key === "number" && !Number.isFinite(key))) return [];
  return [gssdb_indexSpan_(key, key)];
}
