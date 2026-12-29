/**
 * 列の値を指定して読む（table.readBy と、gssdbLoad_ の { table, by }）。条件の形と、要る行だけの読み方（ADR 0021）。
 *
 * 条件の列のどれかに索引があれば、索引で読む（indexRead.js）。ほかの条件は、読んだ行を絞る。
 * 索引が無いときの、要る行だけの読み方（versioned の表で、区画の列でない列の条件があるとき）:
 * 1. 見出しを読んでいなければ、見出しを読む。
 * 2. ID・条件の列・削除の列だけを読み、合う行を決める。
 * 3. その行だけを読み（近い行は 1 つの範囲にまとめる）、ID・条件の列・削除の列をもう一度確かめる。
 * それぞれの回は、いくつの表でも、同じスプレッドシートなら 1 回にまとめる。
 *
 * - 2 と 3 の間にほかの人が書くことがある（読むだけの処理はロックを取らない）。行が動いていたら 2 から探し直し、
 *   探し直しても動いていれば全部を読む（それも失敗すれば Error。欠けた結果は返さない）。違う行は返さない。
 * - 読んだ行は、表の picks_.by に条件ごとに入れ、readBy だけが使う。読んだレコード（records_）とは分けて持つので、readAll・readRange・
 *   get・gssdbWriteBatch_ が、一部の行だけを全部と取り違えない。その表に書いたら捨てる（gssdb_callSheetsApi_）。
 */

/** 間がこの行数までなら、1 つの範囲にまとめて読む（数行を余分に読むより、範囲を増やすほうが重いため） */
const GSSDB_SCAN_GAP_ROWS = 20;

/**
 * 1 回のリクエストに並べる行の範囲の長さの目安（URL にしたときの文字数）。batchGet は範囲を URL に並べるので、多すぎると失敗しうる。
 * Sheets API の上限は公開されていないので、小さめにする（超える分は、間の狭いところからまとめるので、読む行が増えるだけ）
 */
const GSSDB_SCAN_QUERY_LENGTH = 2000;

/** 列から探す回数（最初の 1 回と、行が動いていたときの探し直し 1 回）。それでも動いていれば全部を読む */
const GSSDB_SCAN_ATTEMPTS = 2;

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ key: string, values: any[] }} GssdbCondition 1 つの列の条件（values のどれかと同じ）
 * @typedef {{ table: GssdbAnyTable, conditions: GssdbCondition[], key: string }} GssdbScan 要る行だけを読むもの。key: picks_.by のキー
 * @typedef {{ table: GssdbSheetSource, ranges: string[], store: (got: any[][][]) => void, full?: boolean, withState?: boolean }} GssdbReadJob
 *   1 つのシートから読む範囲と、読んだ値の入れ方。full: そのシートの全部を読むか。
 *   withState: 索引に載せた最後の行の記録も一緒に読むか（full なら、いつも読む）
 * @typedef {{ scan: GssdbScan, leaf: GssdbTable, rows: GssdbRecord[], found: GssdbRecord[] }} GssdbScanHit
 *   1 つのシートで合った行。rows: 列だけを読んだもの（_row・ID・条件の列）。found: 行を読んで確かめたもの
 */

/**
 * readBy の中身（区画の表も同じ）
 * @param {GssdbAnyTable} table
 * @param {string | { [key: string]: any }} column
 * @param {any} [value]
 * @return {GssdbRecord[]}
 */
function gssdb_readBy_(table, column, value) {
  const by = typeof column === "string" ? { [column]: value } : column;
  const conditions = gssdb_conditionsOf_(table, by);
  if (gssdb_matchesNothing_(conditions)) return [];
  gssdbLoad_([{ table, by }]);
  const leaves = table.leavesBy_(conditions);
  if (leaves.every((leaf) => leaf.isLoaded_())) {
    return gssdb_pickBy_(leaves.flatMap((leaf) => leaf.records_), conditions);
  }
  return table.picks_.by.get(gssdb_conditionsKey_(conditions)).map((r) => ({ ...r }));
}

/**
 * 条件を確かめて、列ごとの値の一覧にする。条件が無い・無い列・空の値・boolean の列に真偽値でない値は Error
 * @param {GssdbAnyTable} table
 * @param {{ [key: string]: any }} by 列の key → 値（配列なら、どれか）
 * @return {GssdbCondition[]}
 */
function gssdb_conditionsOf_(table, by) {
  const entries = by && typeof by === "object" ? Object.entries(by) : [];
  if (!entries.length) {
    throw new Error(`readBy: 表「${table.def.sheetName}」の条件（{ 列の key: 値 }）がありません（全部を読むなら readAll）。`);
  }
  return entries.map(([key, value]) => {
    const values = Array.isArray(value) ? [...value] : [value];
    gssdb_assertByColumn_(table, key, values);
    return { key, values };
  });
}

/**
 * どの行にも合わない条件か（値の配列が空の列がある）
 * @param {GssdbCondition[]} conditions
 */
function gssdb_matchesNothing_(conditions) {
  return conditions.some(({ values }) => !values.length);
}

/**
 * 条件が同じなら同じになる文字列（列・値の順によらない）
 * @param {GssdbCondition[]} conditions
 * @return {string}
 */
function gssdb_conditionsKey_(conditions) {
  const valueKey = (/** @type {any} */ v) => (v instanceof Date ? `date:${v.getTime()}` : `${typeof v}:${v}`);
  return JSON.stringify(conditions.map(({ key, values }) => [key, [...new Set(values.map(valueKey))].sort()])
    .sort(([a], [b]) => (a < b ? -1 : 1)));
}

/**
 * readBy で読める列・値か（無い列・空の値・boolean の列に真偽値でない値は Error）
 * @param {{ def: GssdbTableDef, columns_: GssdbColumn[] }} table
 * @param {string} column
 * @param {any[]} values
 */
function gssdb_assertByColumn_(table, column, values) {
  const col = table.columns_.find((c) => c.key === column);
  if (!col) throw new Error(`項目「${column}」は表「${table.def.sheetName}」にありません。`);
  for (const value of values) {
    if (value === null || value === undefined || value === "") {
      throw new Error(`readBy: 項目「${column}」の値が空です（空の行を探すことはできません）。`);
    }
    // 文字の "false" などを渡すと、区画の key が別の区画を選び、間違いに気づけないまま空が返るため
    if (col.base === "boolean" && !col.fromCell && typeof value !== "boolean") {
      throw new Error(`readBy: 項目「${column}」（型 ${col.type}）には true か false を渡してください（${gssdb_kindOf_(value)} でした）。`);
    }
  }
}

/**
 * すべての条件に合うか（値が空の列は、どの値とも合わない）
 * @param {GssdbRecord} record
 * @param {GssdbCondition[]} conditions
 */
function gssdb_matchesBy_(record, conditions) {
  return conditions.every(({ key, values }) => {
    const own = record[key];
    if (own === null || own === undefined) return false;
    return values.some((value) => (typeof own === "boolean" && typeof value === "boolean"
      ? own === value : gssdb_compareValues_(own, value) === 0));
  });
}

/**
 * records のうち、すべての条件に合う行のコピー（records の順）
 * @param {GssdbRecord[]} records
 * @param {GssdbCondition[]} conditions
 * @return {GssdbRecord[]}
 */
function gssdb_pickBy_(records, conditions) {
  return records.filter((r) => gssdb_matchesBy_(r, conditions)).map((r) => ({ ...r }));
}

/**
 * 要る行だけを読むか（false なら、条件の区画の全部を読む）
 * - 索引のある列の条件があれば、索引で読む。
 * - versioned でない表は ID が無く、行が動いたことを確かめられない（ふだんはキャッシュから読む小さい表）。
 * - 区画の列だけの条件は、区画の全部が要る。
 * - boolean の列が false の条件は、空のセルにも合う。ほかの列に値がある行を、列だけでは見つけられないので、絞るのには使わない。
 * @param {GssdbAnyTable} table
 * @param {GssdbCondition[]} conditions
 */
function gssdb_needsScan_(table, conditions) {
  if (gssdb_indexCondition_(table, conditions)) return true;
  const partitionKey = table.def.partition ? table.def.partition.column : null;
  return !!table.def.versioned && conditions.some(({ key, values }) => key !== partitionKey
    && !(table.columns_.find((c) => c.key === key).base === "boolean" && values.includes(false)));
}

/**
 * 索引で引く条件（索引のある列の条件のうち、値の数がいちばん少ないもの。無ければ null）
 * @param {GssdbAnyTable} table
 * @param {GssdbCondition[]} conditions
 * @return {{ col: GssdbColumn, spans: GssdbIndexSpan[] }|null}
 */
function gssdb_indexCondition_(table, conditions) {
  const usable = conditions.filter(({ key }) => table.indexes_.some((c) => c.key === key)).sort((a, b) => a.values.length - b.values.length);
  if (!usable.length) return null;
  const [{ key, values }] = usable;
  return { col: table.indexes_.find((c) => c.key === key), spans: values.map((value) => {
    const k = gssdb_indexKey_(value);
    return gssdb_indexSpan_(k, k);
  }) };
}

/**
 * 見出しだけを読む
 * @param {GssdbTable} table
 * @return {GssdbReadJob}
 */
function gssdb_headerJob_(table) {
  return { table, ranges: [table.rangeName_("1:1")], store: (got) => table.loadHeader_(got[0][0] || []) };
}

/**
 * シートの全部を読む
 * @param {GssdbTable} table
 * @return {GssdbReadJob}
 */
function gssdb_fullJob_(table) {
  return { table, full: true, ranges: [table.rangeName_()], store: (got) => {
    table.loadValues_(got[0]);
    table.fromCache_ = false;
  } };
}

/**
 * まとめて読み、それぞれに入れる（スプレッドシートごとに 1 回。無ければ呼ばない）
 * @param {GssdbReadJob[]} jobs
 * @param {GssdbPreload[]} [preload] 同じリクエストで読む表・行
 */
function gssdb_runJobs_(jobs, preload = []) {
  const got = gssdb_batchGetMany_(jobs, preload);
  jobs.forEach((job, i) => job.store(got[i]));
}

/**
 * jobs を読み、scans の要る行だけを読んで picks_.by に入れる。jobs は、scans の最初の回と同じリクエストで読む
 * @param {GssdbReadJob[]} jobs
 * @param {GssdbScan[]} scans
 */
function gssdb_loadWithScans_(jobs, scans) {
  let rest = jobs;
  let pending = scans;
  for (let attempt = 0; pending.length && attempt < GSSDB_SCAN_ATTEMPTS; attempt++) {
    const full = new Set(rest.filter((job) => job.full).map((job) => job.table));
    const plans = pending.map((scan) => ({ scan, index: gssdb_indexCondition_(scan.table, scan.conditions), leaves: scan.table.leavesBy_(scan.conditions) }));
    const unread = (/** @type {GssdbTable[]} */ leaves) => leaves.filter((leaf) => !leaf.isLoaded_() && !full.has(leaf));
    const lookups = plans.flatMap(({ index, leaves }) => (index
      ? unread(leaves).filter((leaf) => !leaf.coveredRead_(index.col.key, index.spans)).map((leaf) => gssdb_newLookup_(leaf, index.col, index.spans, true)) : []));
    const scanned = plans.filter(({ index }) => !index).map(({ scan, leaves }) => ({ scan, leaves: unread(leaves) }));
    const noHeader = [...new Set(scanned.flatMap(({ leaves }) => leaves))].filter((leaf) => !leaf.hasLayout_());
    if (noHeader.length) {
      gssdb_loadGuides_(lookups.map((l) => l.leaf), [...rest, ...noHeader.map(gssdb_headerJob_)]);
      rest = [];
    }
    /** @type {GssdbScanHit[]} */
    const hits = [];
    const columnJobs = scanned.flatMap(({ scan, leaves }) => leaves.map((leaf) => {
      const { columns, ranges } = leaf.columnRanges_([...new Set(["id", ...scan.conditions.map((c) => c.key)])]);
      return { table: leaf, ranges, store: (/** @type {any[][][]} */ got) => {
        const rows = leaf.recordsFromColumns_(columns, got).filter((r) => gssdb_matchesBy_(r, scan.conditions));
        hits.push({ scan, leaf, rows, found: [] });
      } };
    }));
    gssdb_loadPages_(lookups, [...rest, ...columnJobs]);
    rest = [];
    const moved = gssdb_readHits_(hits, lookups);
    gssdb_loadBroken_(lookups);
    for (const { scan, index, leaves } of plans) {
      if (moved.has(scan)) continue;
      scan.table.picks_.by.set(scan.key, leaves.flatMap((leaf) => {
        const hit = hits.find((h) => h.scan === scan && h.leaf === leaf);
        return hit ? hit.found : gssdb_pickBy_(index ? leaf.coveredRead_(index.col.key, index.spans) : leaf.records_, scan.conditions);
      }));
    }
    pending = pending.filter((scan) => moved.has(scan));
    gssdb_reloadCatalogs_(pending);
  }
  const leaves = new Set(pending.flatMap((scan) => scan.table.leavesBy_(scan.conditions)).filter((leaf) => !leaf.isLoaded_()));
  gssdb_runJobs_([...rest, ...[...leaves].map(gssdb_fullJob_)]);
}

/**
 * 区画の表の目録をシートから読み直す（探し直す行が、読んだあとに作られた区画へ移っていることがあるため）
 * @param {GssdbScan[]} scans
 */
function gssdb_reloadCatalogs_(scans) {
  const catalogs = new Set(scans.flatMap(({ table }) => (table instanceof GssdbPartitionedTable ? [table.catalog_] : [])));
  catalogs.forEach((catalog) => gssdb_loadCatalog_(catalog, { noCache: true }));
}

/**
 * 合った行（hits）と、索引で引いた行・まだ索引に無い行（lookups のうち ready のもの）を 1 回で読む。
 * 確かめたものを、hits は found に、lookups は表に入れる（gssdb_settleLookup_。索引が合わなければ broken になる）
 * @param {GssdbScanHit[]} hits
 * @param {GssdbLookup[]} lookups
 * @return {Set<GssdbScan>} 行が動いていて、探し直すもの
 */
function gssdb_readHits_(hits, lookups) {
  const ready = lookups.filter((l) => l.mode === "ready");
  /** @type {Map<GssdbTable, Set<number>>} */
  const rowsOf = new Map();
  /** @type {Map<GssdbTable, number>} 索引に載せた最後の行（確かめるために読む）。ここから下を全部読む */
  const tails = new Map(ready.map(({ leaf, state }) => [leaf, Math.max(state.lastRow, 2)]));
  const add = (/** @type {GssdbTable} */ leaf, /** @type {number} */ row) => {
    if (tails.has(leaf) && row >= tails.get(leaf)) return;
    if (!rowsOf.has(leaf)) rowsOf.set(leaf, new Set());
    rowsOf.get(leaf).add(row);
  };
  for (const { leaf, rows } of hits) rows.forEach((r) => add(leaf, r._row));
  for (const lookup of ready) gssdb_lookupEntries_(lookup).forEach(([, row]) => add(lookup.leaf, row));
  const reads = [...gssdb_rowReads_([...rowsOf].map(([table, rows]) => ({ table, rows: [...rows].sort((a, b) => a - b) }))),
    ...[...tails].map(([table, top]) => ({ table, tops: [top], ranges: [table.rangeName_(`A${top}:${table.lastColumn_()}`)] }))];
  let got;
  try {
    got = gssdb_batchGetMany_(reads);
  } catch (e) {
    // 人が下の行を消し、合った行・索引に載せた最後の行が、シートの行数より下になったとき
    if (!gssdb_isGridLimitError_(e)) throw e;
    ready.forEach((l) => { l.mode = "broken"; });
    return new Set(hits.filter(({ rows }) => rows.length).map(({ scan }) => scan));
  }
  /** @type {Map<GssdbTable, Map<number, any[]>>} */
  const cellsOf = new Map();
  reads.forEach(({ table, tops }, i) => tops.forEach((top, k) => got[i][k].forEach((cells, n) => {
    if (!cellsOf.has(table)) cellsOf.set(table, new Map());
    cellsOf.get(table).set(top + n, cells || []);
  })));
  const started = Date.now();
  /** @type {Set<GssdbScan>} */
  const moved = new Set();
  for (const hit of hits) {
    for (const row of hit.rows) {
      const cells = (cellsOf.get(hit.leaf) || new Map()).get(row._row) || [];
      const record = hit.leaf.fromApiRow_(cells, hit.leaf.layout_(), row._row);
      const state = gssdb_checkRow_(hit, row, record);
      if (state === "moved") moved.add(hit.scan);
      if (state === "same") hit.found.push(record);
    }
  }
  for (const lookup of ready) {
    lookup.cells = cellsOf.get(lookup.leaf) || new Map();
    gssdb_settleLookup_(lookup);
  }
  gssdb_addStats_({ convertMs: Date.now() - started });
  return moved;
}

/**
 * 読んだ行が、列だけを読んだときに合った行のままか
 * @param {GssdbScanHit} hit
 * @param {GssdbRecord} before 列だけを読んだもの
 * @param {GssdbRecord} record 同じ行番号の行を読んだもの
 * @return {"same"|"gone"|"moved"} gone: 消えた・条件に合わなくなった（返さない）。moved: 別の場所にあるかもしれない（探し直す）
 */
function gssdb_checkRow_({ scan, leaf }, before, record) {
  const id = String(before.id ?? "");
  if (String(record.id ?? "") !== id) return "moved";
  // 区画を移った行は、前の区画に同じ ID の削除の行として残る
  if (record[GSSDB_DELETED_KEY] === true) return leaf.partitionKey_ === null ? "gone" : "moved";
  if (gssdb_matchesBy_(record, scan.conditions)) return "same";
  // ID の無い行（人が書いた行）は、値が変わったのか、別の行になったのかを区別できない
  return id ? "gone" : "moved";
}

/**
 * 表の行番号を、読む範囲にまとめる（gssdb_mergeRows_）
 * @param {{ table: GssdbTable, rows: number[] }[]} items rows: 小さい順（1 つ以上）
 * @return {{ table: GssdbTable, ranges: string[], tops: number[] }[]}
 */
function gssdb_rowReads_(items) {
  const merged = gssdb_mergeRows_(items.map(({ table, rows }) => ({ rows,
    rangeOf: (top, bottom) => table.rangeName_(`A${top}:${table.lastColumn_()}${bottom}`) })), GSSDB_SCAN_GAP_ROWS);
  return items.map(({ table }, i) => ({ table, ...merged[i] }));
}

/**
 * 行番号を、読む範囲にまとめる。間が gapRows 行までなら 1 つにし、範囲が多すぎれば、間の狭いところからさらにまとめる
 * （全部を合わせて GSSDB_SCAN_QUERY_LENGTH まで）
 * @param {{ rows: number[], rangeOf: (top: number, bottom: number) => string }[]} items rows: 小さい順（1 つ以上）
 * @param {number} gapRows
 * @return {{ ranges: string[], tops: number[] }[]} tops: 範囲ごとの最初の行番号
 */
function gssdb_mergeRows_(items, gapRows) {
  const costs = items.map(({ rows, rangeOf }) => {
    const largest = rows[rows.length - 1];
    return `&ranges=${encodeURIComponent(rangeOf(largest, largest))}`.length;
  });
  let budget = GSSDB_SCAN_QUERY_LENGTH - costs.reduce((sum, cost) => sum + cost, 0);
  /** @type {Set<number>[]} item ごとの、範囲を分ける位置（rows の番号） */
  const splits = items.map(() => new Set());
  items.flatMap(({ rows }, i) => rows.slice(1).map((row, k) => ({ i, at: k + 1, gap: row - rows[k] - 1 })))
    .filter(({ gap }) => gap > gapRows)
    .sort((a, b) => b.gap - a.gap)
    .forEach(({ i, at }) => {
      budget -= costs[i];
      if (budget >= 0) splits[i].add(at);
    });
  return items.map(({ rows, rangeOf }, i) => {
    const starts = [0, ...[...splits[i]].sort((a, b) => a - b)];
    return { tops: starts.map((at) => rows[at]),
      ranges: starts.map((at, k) => rangeOf(rows[at], rows[(k + 1 < starts.length ? starts[k + 1] : rows.length) - 1])) };
  });
}
