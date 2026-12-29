/**
 * update・updateMany・deleteById の preload（書いてよいかを確かめるのに要る表・行を、書く行と同じリクエストで読む）。
 *
 * - 表を渡せば全体を、行の指定（{ table, id, rowHint, partitionHint }）を渡せばその行だけを読む。
 * - 行の指定で読んだ行は、表の picks_ に入れ、get だけが使う。読んだレコード（records_）とは分けて持つので、readAll・readRange・
 *   readColumns・gssdbWriteBatch_ が、一部の行だけを全部と取り違えない（ADR 0019）。
 * - その表に書いたら picks_ を捨てる（gssdb_callSheetsApi_）。
 */

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ table: GssdbAnyTable, id: string|number, rowHint?: number, partitionHint?: string }} GssdbPreloadRow
 *   行の指定。rowHint・partitionHint: 読んだレコードの _row・_partition（場所の手がかり。無い・外れたときは ID で探す）
 * @typedef {GssdbAnyTable | GssdbPreloadRow} GssdbPreload preload の要素（表の全体か、1 行）
 * @typedef {{ rows: Map<string, GssdbRecord|null>, missed: Set<string>, by: Map<string, GssdbRecord[]> }} GssdbPicks
 *   一部だけを読んだ行。rows: 行の指定で読んだ、ID → 行（探しても無ければ null）。missed: rowHint が外れ、まだ探していない ID。
 *   by: readBy で要る行だけを読んだ、条件（gssdb_conditionsKey_）→ 行（readBy.js）
 * @typedef {{ table: GssdbTable, header: boolean, hints: { picks: GssdbPicks, id: string, row: number }[] }} GssdbPickRead
 *   行の指定のために、1 つのシートから読むもの。hints: 手がかりの行
 */

/** @return {GssdbPicks} */
function gssdb_newPicks_() {
  return { rows: new Map(), missed: new Set(), by: new Map() };
}

/** @param {GssdbPicks} picks */
function gssdb_clearPicks_(picks) {
  picks.rows.clear();
  picks.missed.clear();
  picks.by.clear();
}

/**
 * preload を、全体を読む表と、行の指定に分ける。どちらでもないもの・versioned でない表の行の指定は Error
 * @param {GssdbPreload[]} preload
 * @return {{ tables: GssdbAnyTable[], rows: GssdbPreloadRow[] }}
 */
function gssdb_splitPreload_(preload) {
  /** @type {GssdbAnyTable[]} */
  const tables = [];
  /** @type {GssdbPreloadRow[]} */
  const rows = [];
  for (const item of preload) {
    if (gssdb_isTable_(item)) {
      tables.push(/** @type {GssdbAnyTable} */ (item));
      continue;
    }
    const spec = /** @type {GssdbPreloadRow} */ (item);
    if (!spec || !gssdb_isTable_(spec.table)) {
      throw new Error("preload には、表か、行の指定（{ table, id, rowHint, partitionHint }）を渡してください。");
    }
    if (!spec.table.def.versioned) {
      throw new Error(`表「${spec.table.def.sheetName}」は、preload で行を指定できません（versioned の表だけ。表をそのまま渡してください）。`);
    }
    rows.push(spec);
  }
  return { tables, rows };
}

/** @param {any} value */
function gssdb_isTable_(value) {
  return value instanceof GssdbTable || value instanceof GssdbPartitionedTable;
}

/**
 * readRange の preload は表だけ（行の指定があれば Error）
 * @param {GssdbAnyTable[]} preload
 */
function gssdb_assertPreloadTables_(preload) {
  if (gssdb_splitPreload_(preload).rows.length) {
    throw new Error("readRange の preload には、行の指定を渡せません（update・updateMany・deleteById だけ）。");
  }
}

/**
 * 行の指定のうち、まだ読んでいないもの（全部を読んだ表の行・同じ preload で全体を読む表の行・もう読んだ行・ID が空のものを除く）
 * @param {{ tables: GssdbAnyTable[], rows: GssdbPreloadRow[] }} split gssdb_splitPreload_ の結果
 * @return {GssdbPreloadRow[]}
 */
function gssdb_pendingRows_({ tables, rows }) {
  return rows.filter(({ table, id }) => !gssdb_isEmptyId_(id) && !tables.includes(table) && !table.isLoaded_()
    && !table.picks_.rows.has(String(id)));
}

/** @param {any} id */
function gssdb_isEmptyId_(id) {
  return id === undefined || id === null || id === "";
}

/**
 * 行の指定の、まだ試していない rowHint（無い・もう外れたものは null）
 * @param {GssdbPreloadRow} spec
 * @return {number|null}
 */
function gssdb_untriedHint_({ table, id, rowHint }) {
  return Number.isInteger(rowHint) && rowHint >= 2 && !table.picks_.missed.has(String(id)) ? rowHint : null;
}

/**
 * 行の指定のために読むものを、シートごとにまとめる。手がかりがあればその行を（区画の表は、partitionHint の区画だけ。無ければ全部の
 * 区画）、無ければ、このあと ID で探すのに要る見出しを読む
 * @param {GssdbPreloadRow[]} pending gssdb_pendingRows_ の結果
 * @return {GssdbPickRead[]}
 */
function gssdb_pickReads_(pending) {
  /** @type {Map<GssdbTable, GssdbPickRead>} */
  const byLeaf = new Map();
  for (const spec of pending) {
    const leaves = gssdb_leafTables_([spec.table]);
    const row = gssdb_untriedHint_(spec);
    const hinted = row === null ? [] : leaves.filter((leaf) => gssdb_isEmptyId_(spec.partitionHint)
      || leaf.partitionKey_ === null || leaf.partitionKey_ === String(spec.partitionHint));
    for (const leaf of hinted.length ? hinted : leaves) {
      if (!byLeaf.has(leaf)) byLeaf.set(leaf, { table: leaf, header: !leaf.hasLayout_(), hints: [] });
      if (hinted.length) byLeaf.get(leaf).hints.push({ picks: spec.table.picks_, id: String(spec.id), row });
    }
  }
  return [...byLeaf.values()];
}

/**
 * @param {GssdbPickRead} read
 * @return {string[]}
 */
function gssdb_pickRanges_({ table, header, hints }) {
  return [...(header ? [table.rangeName_("1:1")] : []), ...hints.map(({ row }) => table.rangeName_(`${row}:${row}`))];
}

/**
 * gssdb_pickRanges_ の範囲を読んだ値を入れる。ID が合い、削除の行でなければ、その行を使う
 * @param {GssdbPickRead} read
 * @param {any[][][]} got
 */
function gssdb_storePicks_({ table, header, hints }, got) {
  if (header) table.loadHeader_((got[0] || [])[0] || []);
  hints.forEach(({ picks, id, row }, i) => {
    const cells = got[(header ? 1 : 0) + i][0] || [];
    if (!picks.rows.has(id) && table.isLiveRowOf_(cells, table.layout_(), id)) {
      picks.rows.set(id, table.fromApiRow_(cells, table.layout_(), row));
    }
  });
}

/**
 * preload の表・行で、まだ読んでいないものを読む（guard の前）。手がかりが無い・外れた行は、表ごとにまとめて ID で探す
 * @param {GssdbPreload[]} preload
 */
function gssdb_loadMissing_(preload) {
  const split = gssdb_splitPreload_(preload);
  const extra = split.tables.filter((t) => !t.isLoaded_());
  if (extra.length) gssdbLoad_(extra);
  for (const { table, id } of split.rows) {
    if (gssdb_isEmptyId_(id)) table.picks_.rows.set(String(id), null);
  }
  const pending = gssdb_pendingRows_(split);
  if (pending.some((spec) => gssdb_untriedHint_(spec) !== null)) {
    gssdb_batchGetMany_([], pending);
  }
  /** @type {Map<GssdbAnyTable, Map<string, GssdbPreloadRow>>} */
  const byTable = new Map();
  for (const spec of gssdb_pendingRows_(split)) {
    if (!byTable.has(spec.table)) byTable.set(spec.table, new Map());
    byTable.get(spec.table).set(String(spec.id), spec);
  }
  for (const [table, specs] of byTable) {
    const found = table.findRecords_([...specs.values()].map(({ id, partitionHint }) => ({ id, partitionHint })));
    [...specs.keys()].forEach((id, i) => table.picks_.rows.set(id, found[i]));
  }
}
