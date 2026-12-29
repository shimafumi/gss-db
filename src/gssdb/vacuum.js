/**
 * 表の整理（VACUUM）。削除の列が true の行をシートから取り除いて行を詰め、索引のある表は索引を作り直す（ADR 0024）。
 *
 * - 取り除いた行は戻せない（消した行も、区画を移った行の前の区画に残った行も。人が足した列の値も一緒に消える）。
 * - アプリの利用を止めたメンテナンスの時間に、人が実行する。行番号がずれるので、読んでから行番号で書く処理（本人のロックだけの
 *   update など）が同時に動いていると、違う行に書く。全員共通のロックだけでは、それを止められない。
 * - 書く直前に ID・版・削除の列を読み直し、読んだときと違えば、書かずに止める。
 * - 索引を使わせなくするのと行を取り除くのを、1 回の spreadsheets.batchUpdate で行う。索引を残したまま行がずれると、索引に載せた
 *   最後の行の確かめをすり抜けて、読み落とすことがあるため。作り直す前に止まっても、読むときは全部を読むので、結果は正しい。
 * - どこで止まっても、もう一度実行すれば続きから進む。
 */

/** 1 回の実行で使う時間（ミリ秒）。GAS の上限の 6 分までに、始めた書き込みが終わるようにする */
const GSSDB_VACUUM_BUDGET_MS = 270 * 1000;

/** 1 回の書き込みで取り除く、続いた行の範囲の数（1 回のリクエストが長くなりすぎないように） */
const GSSDB_VACUUM_RANGES = 500;

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ partition: string|null, sheetName: string, removed: number, remaining: number, readOnly: boolean }} GssdbVacuumPart
 *   1 つのシートの結果。partition: 区画のキー（区画の無い表は null）。removed: 取り除いた行の数（dryRun なら、取り除く行の数）。
 *   remaining: シートに残った、ID のある行の数。readOnly: 読むだけの区画なので、何もしなかった
 * @typedef {{ id: string, version: string, deleted: boolean }} GssdbVacuumRow
 * @typedef {{ leaf: GssdbTable, result: GssdbVacuumPart, rows: GssdbVacuumRow[], stateRow: number, maxRows: number }} GssdbVacuumJob
 *   rows: 2 行目からの行。stateRow: 索引のシートの、最後の行の記録の行番号（索引が無い・使えないなら 0）。maxRows: シートの行数
 */

/**
 * 表を整理する。削除の列が true の行を取り除いて詰め、索引のある表は索引を作り直す。取り除いた行は戻せないので、先に dryRun で数を確かめる。
 * アプリの利用を止めて、管理者が実行する。done が false なら、時間切れなので、true になるまで繰り返す
 * @param {GssdbDef} def
 * @param {string} tableKey 定義の tables のキー（versioned の表）
 * @param {{ dryRun?: boolean, spreadsheet?: GoogleAppsScript.Spreadsheet.Spreadsheet, budgetMs?: number }} [options]
 *   dryRun: 書かずに、取り除く行の数だけを返す。spreadsheet: 省くと既定のスプレッドシート。budgetMs: この時間を過ぎたら、次の書き込みに進まない
 * @return {{ done: boolean, partitions: GssdbVacuumPart[] }} partitions: 区画のキーの順（区画の無い表は 1 つ）。実行ログにも出す
 */
function gssdbVacuumTable_(def, tableKey, { dryRun = false, spreadsheet, budgetMs = GSSDB_VACUUM_BUDGET_MS } = {}) {
  const started = Date.now();
  const table = Object.prototype.hasOwnProperty.call(def.tables, tableKey) ? gssdbOpen_(def, spreadsheet)[tableKey] : null;
  if (!table) throw new Error(`表「${tableKey}」は定義にありません。`);
  if (!table.def.versioned) {
    throw new Error(`表「${table.def.sheetName}」は gssdbVacuumTable_ できません（versioned の表だけ）。`);
  }
  let acted = false;
  /** 次の書き込みに進んでよいか。繰り返し実行すれば必ず終わるよう、1 回目の書き込みは、いつも進める */
  const proceed = () => {
    if (acted && Date.now() - started >= budgetMs) return false;
    acted = true;
    return true;
  };
  const run = () => {
    const jobs = gssdb_vacuumJobs_(table);
    const done = dryRun || jobs.filter((job) => !job.result.readOnly).every((job) => gssdb_vacuumSheet_(job, proceed));
    return { done, partitions: jobs.map((job) => (dryRun ? gssdb_vacuumForecast_(job) : job.result)) };
  };
  const result = dryRun ? run() : gssdbWithScriptLock_(run, 30000);
  Logger.log([
    `${table.def.sheetName}: ${dryRun ? "試し実行（書いていません）" : result.done ? "整理しました" : "まだ途中です。もう一度実行してください"}`,
    ...result.partitions.map((p) => `  ${p.sheetName}: ${p.readOnly ? "読むだけの区画なので、何もしません"
      : `${dryRun ? "取り除く行" : "取り除いた行"} ${p.removed}`}・残る行 ${p.remaining}`),
  ].join("\n"));
  return result;
}

/**
 * シートごとに、行と、索引・シートの今の様子を読む
 * @param {GssdbAnyTable} table
 * @return {GssdbVacuumJob[]}
 */
function gssdb_vacuumJobs_(table) {
  if (table instanceof GssdbPartitionedTable) gssdb_loadCatalog_(table.catalog_, { noCache: true });
  const parts = table instanceof GssdbPartitionedTable
    ? table.parts_().map(({ leaf, entry }) => ({ leaf, partition: entry.key, readOnly: entry.readOnly }))
    : [{ leaf: table, partition: null, readOnly: false }];
  const leaves = parts.map((p) => p.leaf);
  gssdb_loadHeaders_(leaves);
  const indexed = leaves.filter((leaf) => leaf.indexes_.length);
  // キャッシュの案内は古いことがある。違う行を記録と取り違えて消さないよう、シートから読む
  gssdb_forgetGuides_(indexed);
  gssdb_loadGuides_(indexed, []);
  const got = gssdb_batchGetMany_(leaves.map((leaf) => ({ table: leaf, ranges: gssdb_vacuumRanges_(leaf) })));
  return parts.map(({ leaf, partition, readOnly }, i) => {
    const rows = gssdb_vacuumRows_(leaf, got[i]);
    return { leaf, rows, stateRow: leaf.guide_ ? leaf.guide_.stateRow : 0, maxRows: leaf.sheet_().getMaxRows(),
      result: { partition, sheetName: leaf.def.sheetName, removed: 0, remaining: gssdb_vacuumCount_(rows), readOnly } };
  });
}

/**
 * 1 つのシートを整理する
 * @param {GssdbVacuumJob} job rows・maxRows・result を、書くたびに今のシートに合わせて直す
 * @param {() => boolean} proceed 次の書き込みに進んでよいか
 * @return {boolean} 終わったか（時間切れなら false）
 */
function gssdb_vacuumSheet_(job, proceed) {
  const { leaf, result } = job;
  let stateRow = job.stateRow;
  for (;;) {
    const ranges = gssdb_vacuumDeletedRanges_(job.rows).slice(0, GSSDB_VACUUM_RANGES);
    if (!ranges.length) break;
    if (!proceed()) return false;
    gssdb_assertVacuumRows_(job);
    const count = ranges.reduce((n, { from, to }) => n + to - from + 1, 0);
    const sheet = leaf.sheet_();
    const sheetId = sheet.getSheetId();
    /** @type {any[]} */
    const requests = stateRow ? [gssdb_indexCellsRequest_(leaf, stateRow, 0, GSSDB_INDEX_HEADERS.map(() => ""))] : [];
    // Sheets API は、固定した行より下の行をすべて消すリクエストを断るので、空の行を 1 つ残す
    if (job.maxRows - count <= Math.max(sheet.getFrozenRows(), 1)) {
      requests.push({ appendDimension: { sheetId, dimension: "ROWS", length: 1 } });
      job.maxRows++;
    }
    requests.push(...ranges.map(({ from, to }) => ({ deleteDimension: { range: { sheetId, dimension: "ROWS", startIndex: from - 1, endIndex: to } } })));
    gssdb_batchUpdate_("gssdbVacuumTable_", [leaf], [leaf.spreadsheetId_()], requests);
    stateRow = 0;
    job.maxRows -= count;
    const bottom = ranges[ranges.length - 1].from;
    job.rows = gssdb_trimVacuumRows_(job.rows.filter((row, i) => i + 2 < bottom || !row.deleted));
    result.removed += count;
    result.remaining = gssdb_vacuumCount_(job.rows);
  }
  // 行を取り除いた・前の実行が作り直す前に止まった
  if (leaf.indexes_.length && !stateRow) {
    if (!proceed()) return false;
    gssdb_dropIndex_(leaf);
    gssdb_buildIndex_(leaf);
  }
  return true;
}

/**
 * dryRun で返す結果
 * @param {GssdbVacuumJob} job
 * @return {GssdbVacuumPart}
 */
function gssdb_vacuumForecast_({ rows, result }) {
  if (result.readOnly) return result;
  return { ...result, removed: rows.filter((row) => row.deleted).length, remaining: gssdb_vacuumCount_(rows.filter((row) => !row.deleted)) };
}

/**
 * 今のシートの行が、手元の行と同じことを確かめる（違えば GssdbError）
 * @param {GssdbVacuumJob} job
 */
function gssdb_assertVacuumRows_({ leaf, rows }) {
  const now = gssdb_vacuumRows_(leaf, leaf.batchGet_(gssdb_vacuumRanges_(leaf)));
  if (JSON.stringify(now) !== JSON.stringify(rows)) {
    throw new GssdbError(`シート「${leaf.def.sheetName}」の行が、読んだあとに変わりました（ほかの書き込みが動いています）。`
      + "このシートの続きは書かずに止めました。アプリの利用を止めてから、もう一度実行してください。");
  }
}

/**
 * ID・版・削除の列の範囲
 * @param {GssdbTable} leaf
 * @return {string[]}
 */
function gssdb_vacuumRanges_(leaf) {
  const layout = leaf.layout_();
  return ["id", "version", GSSDB_DELETED_KEY].map((key) => {
    const letter = gssdbColumnLetter_(layout[key] + 1);
    return leaf.rangeName_(`${letter}2:${letter}`);
  });
}

/**
 * gssdb_vacuumRanges_ を読んだ値 → 2 行目からの行
 * @param {GssdbTable} leaf
 * @param {any[][][]} got
 * @return {GssdbVacuumRow[]}
 */
function gssdb_vacuumRows_(leaf, got) {
  const [ids, versions, deleted] = got.map((values) => values.map((cells) => (cells || [])[0] ?? ""));
  return gssdb_trimVacuumRows_(Array.from({ length: Math.max(ids.length, versions.length, deleted.length) }, (_, i) => (
    { id: String(ids[i] ?? ""), version: String(versions[i] ?? ""), deleted: leaf.isDeletedCell_(deleted[i]) })));
}

/**
 * 末尾の空の行を除く（Sheets API は末尾の空の行を返さないので、取り除いたあとの手元の行と、読み直した行をそろえる）
 * @param {GssdbVacuumRow[]} rows
 * @return {GssdbVacuumRow[]}
 */
function gssdb_trimVacuumRows_(rows) {
  let { length } = rows;
  while (length && !rows[length - 1].id && !rows[length - 1].version && !rows[length - 1].deleted) length--;
  return rows.slice(0, length);
}

/**
 * ID のある行の数
 * @param {GssdbVacuumRow[]} rows
 */
function gssdb_vacuumCount_(rows) {
  return rows.filter((row) => row.id !== "").length;
}

/**
 * 削除の行の、続いた範囲（シートの行番号。取り除いてもほかの範囲の行番号がずれないよう、下から）
 * @param {GssdbVacuumRow[]} rows
 * @return {{ from: number, to: number }[]}
 */
function gssdb_vacuumDeletedRanges_(rows) {
  /** @type {{ from: number, to: number }[]} */
  const ranges = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    if (!rows[i].deleted) continue;
    const last = ranges[ranges.length - 1];
    if (last && last.from === i + 3) last.from = i + 2; else ranges.push({ from: i + 2, to: i + 2 });
  }
  return ranges;
}
