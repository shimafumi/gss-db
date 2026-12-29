/**
 * 計測: 表の整理（gssdbVacuumTable_）にかかる時間と、前後の読み込みの時間を、本物の GAS で測る。
 * 利用者が GAS エディタから benchVacuumRun → benchVacuumCleanup の順に実行する（手順は bench/README.md）。
 *
 * - 「ふだん読む行」（active）と「しまった行」（archived）に区画を分けた架空の表を、組み合わせごとに一時的なスプレッドシートに作り、
 *   読む → 試し実行 → 整理 → 読む、の順に測って捨てる。
 * - 時間（budgetMs）を過ぎたら次の組み合わせに進まず、進み具合をスクリプトのプロパティに残す。もう一度実行すると続きから進む。
 */

/** 既定の値（変え方は benchShapes.js と同じ） */
const BENCH_VACUUM_DEFAULTS = Object.freeze({
  live: 120,              // active の、削除でない行
  moved: 3000,            // active に残った、区画を移った行
  archived: 2800,         // archived の、削除でない行
  repeat: 5,
  budgetMs: 120 * 1000,   // これを過ぎたら、次の組み合わせを始めない（1 つの組み合わせは途中で止められない）
  quotaPerMinute: 55,
});

const BENCH_VACUUM_STATE_KEY = "GSSDB_BENCH_VACUUM_STATE";

/** 測る組み合わせ。scattered: archived にも、1 行おきに削除の行がある（取り除く範囲の数がいちばん多くなる並び） */
const BENCH_VACUUM_CASES = Object.freeze([
  { label: "移った行が残る", scattered: false, indexed: false },
  { label: "移った行が残る・索引", scattered: false, indexed: true },
  { label: "1 行おきに削除の行", scattered: true, indexed: false },
  { label: "1 行おきに削除の行・索引", scattered: true, indexed: true },
]);

const BENCH_VACUUM_HEADERS = Object.freeze([
  "計測", "日時", "組み合わせ", "操作", "回数", "全体 ms（中央値）", "最小〜最大 ms", "読みの回数", "書きの回数", "読んだ行", "返した行・取り除いた行",
]);

/**
 * @typedef {{ live: number, moved: number, archived: number, repeat: number, budgetMs: number, quotaPerMinute: number }} BenchVacuumOptions
 * @typedef {{ options: BenchVacuumOptions, resultId: string, runCount: number, next: number, workId: string }} BenchVacuumState
 *   next: 次に測る組み合わせの番号。workId: 測っている途中のスプレッドシート（無ければ ""）
 */

/**
 * 組み合わせを順に測り、結果のシートに書く（何度実行しても続きから進む。終わったあとに実行すると、測り直す）
 * @param {Partial<BenchVacuumOptions>} [options] 最初の実行のものを使う
 * @return {string[]} 測った結果と進み具合
 */
function benchVacuumRun(options = {}) {
  const started = Date.now();
  const state = benchVacuumLoadState_() || benchVacuumCreate_({ ...BENCH_VACUUM_DEFAULTS, ...options });
  if (state.next >= BENCH_VACUUM_CASES.length) {
    state.next = 0;
    state.runCount++;
  }
  const result = SpreadsheetApp.openById(state.resultId);
  const sheet = result.getSheetByName("結果");
  const lines = [];
  gssdbWithQuotaWait_(state.options.quotaPerMinute, () => {
    do {
      const rows = benchVacuumMeasure_(state, BENCH_VACUUM_CASES[state.next]);
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      lines.push(...rows.map((r) => r.slice(2).join(" | ")));
      state.next++;
      benchVacuumSaveState_(state);
    } while (state.next < BENCH_VACUUM_CASES.length && Date.now() - started < state.options.budgetMs);
  });
  lines.push(state.next >= BENCH_VACUUM_CASES.length ? `終わりました。結果: ${result.getUrl()}`
    : `${state.next} / ${BENCH_VACUUM_CASES.length} まで。もう一度 benchVacuumRun を実行してください。`);
  Logger.log(lines.join("\n"));
  return lines;
}

/**
 * 測っている途中のスプレッドシートがあればゴミ箱に入れ、進み具合を消す。結果のスプレッドシートは残す
 * @return {string[]}
 */
function benchVacuumCleanup() {
  const state = benchVacuumLoadState_();
  if (!state) return ["片づけるものはありません。"];
  if (state.workId) DriveApp.getFileById(state.workId).setTrashed(true);
  PropertiesService.getScriptProperties().deleteProperty(BENCH_VACUUM_STATE_KEY);
  const lines = [`進み具合を消しました。結果は残しています: ${SpreadsheetApp.openById(state.resultId).getUrl()}`];
  Logger.log(lines.join("\n"));
  return lines;
}

// ---------- ここから下は、このファイルの中だけで使う ----------

/**
 * @param {boolean} indexed
 * @return {GssdbDef}
 */
function benchVacuumDefOf_(indexed) {
  /** @type {GssdbTableDef} */
  const table = {
    sheetName: "records",
    versioned: true,
    columns: [...BENCH_COLUMNS.map((c) => ({ ...c })), { key: "archived", name: "archived", type: "boolean" }],
    partition: { column: "archived", key: (v) => (v ? "archived" : "active") },
    ...BENCH_STAMPS,
  };
  if (indexed) table.indexes = [{ column: "start" }];
  return { tables: { LOG: table }, cache: { prefix: "gssdb-bench-vacuum:" } };
}

/**
 * 整理する前の行（active は、削除でない行を、残った行の間に均等に並べる）
 * @param {BenchVacuumOptions} options
 * @param {boolean} scattered
 * @return {{ [key: string]: any }[]}
 */
function benchVacuumRecords_({ live, moved, archived }, scattered) {
  const begin = new Date(2026, 0, 1).getTime();
  const record = (/** @type {string} */ id, /** @type {number} */ i, /** @type {boolean} */ isArchived, /** @type {boolean} */ deleted) => ({
    id, recorder: `記録者${(i % 8) + 1}`, name: `作業${i + 1}`, start: new Date(begin + i * 60000), end: null, archived: isArchived, deleted });
  const records = [];
  let placed = 0;
  for (let i = 0; i < live + moved; i++) {
    const isLive = Math.floor(((i + 1) * live) / (live + moved)) > placed;
    if (isLive) placed++;
    records.push(record(isLive ? `live-${placed}` : `old-${(i - placed) % archived}`, i, false, !isLive));
  }
  for (let i = 0; i < archived; i++) {
    records.push(record(`old-${i}`, i, true, false));
    if (scattered) records.push(record(`gone-${i}`, i, true, true));
  }
  return records;
}

/**
 * 1 つの組み合わせを測る
 * @param {BenchVacuumState} state
 * @param {{ label: string, scattered: boolean, indexed: boolean }} target
 * @return {any[][]} 結果のシートの行
 */
function benchVacuumMeasure_(state, { label, scattered, indexed }) {
  // 前の実行が、この組み合わせの途中で止まっていれば、その分を捨てて始めからやり直す
  if (state.workId) DriveApp.getFileById(state.workId).setTrashed(true);
  const ss = SpreadsheetApp.create(`gss-db 整理の計測（${label}）`);
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
  state.workId = ss.getId();
  benchVacuumSaveState_(state);
  const def = benchVacuumDefOf_(indexed);
  const open = () => gssdbOpen_(def, ss).LOG;
  gssdbPrepareDb_(def, { spreadsheet: ss });
  open().replaceAll(benchVacuumRecords_(state.options, scattered), "bench");
  open().readAll();   // 目録をキャッシュに入れる
  /** @type {any[][]} */
  const rows = [];
  const measure = (/** @type {string} */ op, /** @type {number} */ repeat, /** @type {() => number} */ fn) => {
    const got = Array.from({ length: repeat }, () => gssdbWithStats_(fn));
    const ms = got.map(({ stats }) => stats.ms - stats.waitMs).sort((a, b) => a - b);
    const { result, stats } = got[got.length - 1];
    rows.push([`第 ${state.runCount} 回`, new Date(), label, op, repeat, ms[Math.floor(ms.length / 2)], `${ms[0]}〜${ms[ms.length - 1]}`,
      stats.reads, stats.writes, stats.rowsRead, result]);
    return result;
  };
  const reads = (/** @type {string} */ when) => [
    measure(`${when}: ふだん読む行を読む`, state.options.repeat, () => open().readBy("archived", false).length),
    measure(`${when}: 全部を読む`, state.options.repeat, () => open().readAll().length),
  ].join("・");
  const removed = (/** @type {{ partitions: GssdbVacuumPart[] }} */ result) => result.partitions.reduce((n, p) => n + p.removed, 0);
  const before = reads("前");
  measure("試し実行", 1, () => removed(gssdbVacuumTable_(def, "LOG", { dryRun: true, spreadsheet: ss })));
  let done = false;
  measure("整理", 1, () => {
    const result = gssdbVacuumTable_(def, "LOG", { spreadsheet: ss });
    done = result.done;
    return removed(result);
  });
  if (!done) rows[rows.length - 1][3] = "整理（時間切れ。途中まで）";
  const after = reads("後");
  if (before !== after) throw new Error(`整理の前後で、読んだ行の数が違います（${label}: 前 ${before}、後 ${after}）。`);
  DriveApp.getFileById(state.workId).setTrashed(true);
  state.workId = "";
  return rows;
}

/**
 * @param {BenchVacuumOptions} options
 * @return {BenchVacuumState}
 */
function benchVacuumCreate_(options) {
  const result = SpreadsheetApp.create("gss-db 整理の計測の結果");
  const sheet = result.insertSheet("結果");
  sheet.getRange(1, 1, 1, BENCH_VACUUM_HEADERS.length).setValues([[...BENCH_VACUUM_HEADERS]]);
  sheet.setFrozenRows(1);
  const state = { options, resultId: result.getId(), runCount: 1, next: 0, workId: "" };
  benchVacuumSaveState_(state);
  return state;
}

/** @return {BenchVacuumState|null} */
function benchVacuumLoadState_() {
  const text = PropertiesService.getScriptProperties().getProperty(BENCH_VACUUM_STATE_KEY);
  return text ? JSON.parse(text) : null;
}

/** @param {BenchVacuumState} state */
function benchVacuumSaveState_(state) {
  PropertiesService.getScriptProperties().setProperty(BENCH_VACUUM_STATE_KEY, JSON.stringify(state));
}
