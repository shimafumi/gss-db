/**
 * 計測: 表の 4 つの形（どれも無い・区画だけ・索引だけ・区画と索引）の速さを、本物の GAS で比べる。
 * 利用者が GAS エディタから benchPrepare → benchRun → benchCleanup の順に実行する（手順は bench/README.md）。
 *
 * - 架空の表「記録」を、形ごとの一時的なスプレッドシート（4 つ）に同じ行で作り、同じ操作を形ごとに測る。
 * - 結果は、結果のスプレッドシート（benchCleanup でも残す）の「結果」「まとめ」のシートに出す。
 * - GAS の 1 回の実行は 6 分までなので、benchPrepare・benchRun は時間（budgetMs）で止まり、進み具合をスクリプトのプロパティに残す。
 *   もう一度実行すると続きから進む。
 * - Sheets API の 1 分あたりの回数の上限に当たらないよう、gssdbWithQuotaWait_ の中で動かす。待った時間は「全体 ms」から除く。
 * このファイルは gss-db を使う側のコードと同じ書き方にする（トップレベルには値だけを書く）。
 */

/** 既定の値（benchPrepare・benchRun の引数で変えられる。エディタからは引数を渡せないので、変えるときは bench/README.md の書き方で） */
const BENCH_DEFAULTS = Object.freeze({
  totalRows: 62720,      // 行の数
  months: 36,            // 今日までの何か月に並べるか
  people: 8,             // 記録者の数（行ごとに回す）
  batchRows: 5000,       // benchPrepare で 1 回に書く行の数
  repeat: 3,             // benchRun で、形 × 操作ごとに測る回数
  budgetMs: 270 * 1000,  // 1 回の実行で使う時間（これを過ぎたら止めて、次の実行で続ける）
  quotaPerMinute: 55,    // Sheets API の 1 分あたりの回数（読み込み・書き込みのそれぞれ）
});

/** スクリプトのプロパティの、進み具合のキー */
const BENCH_STATE_KEY = "GSSDB_BENCH_STATE";

/** 形（key: 定義を作るときの名前。label: 結果に出す名前） */
const BENCH_SHAPES = Object.freeze([
  { key: "plain", label: "どれも無い" },
  { key: "partition", label: "区画だけ" },
  { key: "index", label: "索引だけ" },
  { key: "both", label: "区画と索引" },
]);

/** 測る操作 */
const BENCH_OPS = Object.freeze([
  { key: "week", label: "最近 1 週間を読む" },
  { key: "month", label: "最近 1 か月を読む" },
  { key: "insert", label: "1 件足す（1 か月を読み、gssdbWriteBatch_）" },
  { key: "fixByRange", label: "1 年前の 1 件を直す（その週を読み、gssdbWriteBatch_）" },
  { key: "fixByHint", label: "1 年前の 1 件を直す（update ＋ rowHint）" },
  { key: "year", label: "1 年分を読む（前の年の 1〜12 月）" },
  { key: "moveByRange", label: "区画のキーを変える（その週を読み、gssdbWriteBatch_）" },
  { key: "moveByHint", label: "区画のキーを変える（update ＋ rowHint）" },
]);

/** 結果のシートの見出し */
const BENCH_RESULT_HEADERS = Object.freeze([
  "計測", "日時", "形", "操作", "回", "全体 ms", "待ち ms", "読み ms", "書き ms", "値に変える ms",
  "読んだ行", "返した行", "読みの回数", "書きの回数",
]);

/** 架空の表「records」の列（システムの列は既定のまま） */
const BENCH_COLUMNS = Object.freeze([
  { key: "recorder", name: "recorder", type: "text" },
  { key: "name", name: "name", type: "text" },
  { key: "start", name: "start", type: "datetime" },
  { key: "end", name: "end", type: "datetime" },
  { key: "createdAt", name: "created_at", type: "datetime" },
  { key: "createdBy", name: "created_by", type: "text" },
  { key: "updatedAt", name: "updated_at", type: "datetime" },
  { key: "updatedBy", name: "updated_by", type: "text" },
]);

/** 「records」の作成日時・作成者・最終更新日時・最終更新者の入れ方 */
const BENCH_STAMPS = Object.freeze({
  onInsert: (/** @type {{ [key: string]: any }} */ record, /** @type {GssdbHookContext} */ { user, now }) => ({
    createdAt: record.createdAt || now, createdBy: record.createdBy || user, updatedAt: now, updatedBy: user,
  }),
  onUpdate: (/** @type {GssdbRecord} */ next, /** @type {GssdbRecord} */ current, /** @type {GssdbHookContext} */ { user, now }) =>
    ({ updatedAt: now, updatedBy: user }),
  onDelete: (/** @type {GssdbRecord} */ current, /** @type {GssdbHookContext} */ { user, now }) => ({ updatedAt: now, updatedBy: user }),
});

/**
 * @typedef {{ totalRows: number, months: number, people: number, batchRows: number, repeat: number, budgetMs: number, quotaPerMinute: number }} BenchOptions
 * @typedef {{ options: BenchOptions, dataEnd: string, spreadsheets: { [shape: string]: string }, resultId: string,
 *   inserted: { [shape: string]: number }, indexed?: { [shape: string]: boolean }, runCount?: number,
 *   run: { name: string, repeat: number, next: number } | null }} BenchState
 *   dataEnd: 行を並べた最後の日時（ISO。操作の「今」にする）。inserted: 形ごとの、書いた行の数。
 *   indexed: 索引のある形の、行を書いたあとに索引を作り直したか。
 *   runCount: benchRun で始めた計測の数。run: 今の計測の進み具合（name は結果のシートの「計測」の列）
 * @typedef {{ shape: string, op: string, round: number }} BenchStep
 */

/**
 * 形ごとの一時的なスプレッドシートを作り、架空の記録を入れる（何度実行しても続きから進む）。
 * 最初の実行で、スプレッドシート（形ごと 4 つと結果 1 つ）を作り、DB の準備をする。options は最初の実行のものを使う
 * @param {Partial<BenchOptions>} [options]
 * @return {string[]} 進み具合
 */
function benchPrepare(options = {}) {
  const started = Date.now();
  let state = benchLoadState_();
  const lines = [];
  if (!state) {
    state = benchCreate_({ ...BENCH_DEFAULTS, ...options });
    lines.push("スプレッドシートを作りました。");
  } else if (Object.keys(options).length) {
    lines.push("準備の途中なので、引数は使わず、最初の実行の値で続けます（やり直すときは benchCleanup）。");
  }
  const o = state.options;
  state.indexed = state.indexed || {};
  gssdbWithQuotaWait_(o.quotaPerMinute, () => {
    let wrote = false;
    for (const { key } of BENCH_SHAPES) {
      const ss = SpreadsheetApp.openById(state.spreadsheets[key]);
      while (state.inserted[key] < o.totalRows) {
        if (wrote && Date.now() - started >= o.budgetMs) return;
        const from = state.inserted[key];
        const to = Math.min(from + o.batchRows, o.totalRows);
        const records = [];
        for (let i = from; i < to; i++) records.push(benchRecord_(state, i));
        gssdbWithScriptLock_(() => gssdbOpen_(benchDefOf_(key), ss).LOG.insertMany(records, "bench"));
        state.inserted[key] = to;
        benchSaveState_(state);
        wrote = true;
      }
      if (benchHasIndex_(key) && !state.indexed[key]) {
        if (wrote && Date.now() - started >= o.budgetMs) return;
        // どの索引のある形も、全部の行が索引に入った同じ状態から測り始めるため、DB の準備で作り直す
        gssdbPrepareDb_(benchDefOf_(key), { spreadsheet: ss });
        state.indexed[key] = true;
        benchSaveState_(state);
        wrote = true;
      }
    }
  });
  const done = benchPrepared_(state);
  lines.push(...BENCH_SHAPES.map(({ key, label }) => `${label}: ${state.inserted[key]} / ${o.totalRows} 行`));
  lines.push(done ? "準備ができました。benchRun を実行してください。" : "まだ途中です。もう一度 benchPrepare を実行してください。");
  Logger.log(lines.join("\n"));
  return lines;
}

/**
 * 4 つの形で、操作ごとに repeat 回ずつ測り、結果のシートに 1 回ごとに書く（何度実行しても続きから進む）。
 * 全部終わったら「まとめ」のシート（形 × 操作の全体 ms・読んだ行の中央値）を作る。終わったあとに実行すると、新しく測り直す
 * @param {{ repeat?: number, budgetMs?: number }} [options] 省くと benchPrepare の値
 * @return {string[]} 進み具合
 */
function benchRun(options = {}) {
  const started = Date.now();
  const state = benchLoadState_();
  if (!state || !benchPrepared_(state)) {
    throw new Error("先に benchPrepare を、最後まで実行してください。");
  }
  const budgetMs = options.budgetMs ?? state.options.budgetMs;
  if (!state.run || state.run.next >= benchSteps_(state.run.repeat).length) {
    state.runCount = (state.runCount || 0) + 1;
    // 結果のシートで計測を見分ける名前（日時の文字は、シートに書くと日付として読まれることがあるので使わない）
    state.run = { name: `第 ${state.runCount} 回`, repeat: options.repeat ?? state.options.repeat, next: 0 };
    benchSaveState_(state);
  }
  const steps = benchSteps_(state.run.repeat);
  const result = SpreadsheetApp.openById(state.resultId);
  const sheet = result.getSheetByName("結果");
  gssdbWithQuotaWait_(state.options.quotaPerMinute, () => {
    let measured = false;
    while (state.run.next < steps.length) {
      if (measured && Date.now() - started >= budgetMs) return;
      const row = benchMeasure_(state, steps[state.run.next]);
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
      state.run.next++;
      benchSaveState_(state);
      measured = true;
    }
  });
  const done = state.run.next >= steps.length;
  if (done) {
    benchWriteSummary_(result, state.run.name);
  }
  const lines = [`${state.run.next} / ${steps.length} 回を測りました。`,
    done ? `終わりました。結果: ${result.getUrl()}` : "まだ途中です。もう一度 benchRun を実行してください。"];
  Logger.log(lines.join("\n"));
  return lines;
}

/**
 * 形ごとのスプレッドシート（4 つ）をゴミ箱に入れ、進み具合を消す。結果のスプレッドシートは残す
 * @return {string[]}
 */
function benchCleanup() {
  const state = benchLoadState_();
  if (!state) {
    return ["片づけるものはありません。"];
  }
  for (const id of Object.values(state.spreadsheets)) {
    DriveApp.getFileById(id).setTrashed(true);
  }
  PropertiesService.getScriptProperties().deleteProperty(BENCH_STATE_KEY);
  const lines = ["形ごとのスプレッドシートをゴミ箱に入れました。", `結果のスプレッドシートは残しています: ${SpreadsheetApp.openById(state.resultId).getUrl()}`];
  Logger.log(lines.join("\n"));
  return lines;
}

// ---------- ここから下は、このファイルの中だけで使う ----------

/**
 * 形の定義（架空の表「記録」。区画は開始の年、索引は開始）
 * @param {string} shape
 * @return {GssdbDef}
 */
function benchDefOf_(shape) {
  /** @type {GssdbTableDef} */
  const table = { sheetName: "records", versioned: true, columns: BENCH_COLUMNS.map((c) => ({ ...c })), ...BENCH_STAMPS };
  if (shape === "partition" || shape === "both") {
    table.partition = { column: "start", key: (v) => String(v.getFullYear()) };
  }
  if (shape === "index" || shape === "both") {
    table.indexes = [{ column: "start" }];
  }
  return { tables: { LOG: table }, cache: { prefix: `gssdb-bench:${shape}:` } };
}

/**
 * @param {string} shape
 * @return {boolean} 索引のある形か
 */
function benchHasIndex_(shape) {
  return shape === "index" || shape === "both";
}

/**
 * 準備が終わったか（全部の行を足し、索引のある形は索引を作り直した）
 * @param {BenchState} state
 * @return {boolean}
 */
function benchPrepared_(state) {
  return BENCH_SHAPES.every(({ key }) => state.inserted[key] >= state.options.totalRows && (!benchHasIndex_(key) || !!(state.indexed || {})[key]));
}

/**
 * スプレッドシート（形ごとと結果）を作ってDB の準備をし、進み具合を残す
 * @param {BenchOptions} options
 * @return {BenchState}
 */
function benchCreate_(options) {
  const timeZone = Session.getScriptTimeZone();
  /** @type {{ [shape: string]: string }} */
  const spreadsheets = {};
  for (const { key, label } of BENCH_SHAPES) {
    const ss = SpreadsheetApp.create(`gss-db 計測（${label}）`);
    // 日付は通し番号で書くので、スプレッドシートとスクリプトのタイムゾーンをそろえる
    ss.setSpreadsheetTimeZone(timeZone);
    gssdbPrepareDb_(benchDefOf_(key), { spreadsheet: ss });
    spreadsheets[key] = ss.getId();
  }
  const result = SpreadsheetApp.create("gss-db 計測の結果");
  result.setSpreadsheetTimeZone(timeZone);
  const sheet = result.insertSheet("結果");
  sheet.getRange(1, 1, 1, BENCH_RESULT_HEADERS.length).setValues([[...BENCH_RESULT_HEADERS]]);
  sheet.setFrozenRows(1);
  /** @type {BenchState} */
  const state = { options, dataEnd: new Date().toISOString(), spreadsheets, resultId: result.getId(),
    inserted: Object.fromEntries(BENCH_SHAPES.map(({ key }) => [key, 0])), indexed: {}, run: null };
  benchSaveState_(state);
  return state;
}

/** @return {BenchState|null} */
function benchLoadState_() {
  const text = PropertiesService.getScriptProperties().getProperty(BENCH_STATE_KEY);
  return text ? JSON.parse(text) : null;
}

/** @param {BenchState} state */
function benchSaveState_(state) {
  PropertiesService.getScriptProperties().setProperty(BENCH_STATE_KEY, JSON.stringify(state));
}

/**
 * i 番目の行。開始は「今日までの months か月」に均等に並べる（足した順に開始が並ぶ）。作成日時はその日の 18 時
 * @param {BenchState} state
 * @param {number} i
 * @return {{ [key: string]: any }}
 */
function benchRecord_(state, i) {
  const o = state.options;
  const end = new Date(state.dataEnd);
  const begin = new Date(end);
  begin.setMonth(begin.getMonth() - o.months);
  const step = (end.getTime() - begin.getTime()) / o.totalRows;
  const start = new Date(Math.floor((begin.getTime() + step * (i + 0.5)) / 60000) * 60000);
  const createdAt = new Date(start);
  createdAt.setHours(18, 0, 0, 0);
  return {
    id: `bench-${String(i).padStart(7, "0")}`,
    recorder: `記録者${(i % o.people) + 1}`,
    name: `作業${i + 1}`,
    start,
    end: new Date(start.getTime() + 30 * 60 * 1000),
    createdAt,
  };
}

/**
 * benchRun で測る順（形ごとに、操作 × 回）
 * @param {number} repeat
 * @return {BenchStep[]}
 */
function benchSteps_(repeat) {
  /** @type {BenchStep[]} */
  const steps = [];
  for (const { key: shape } of BENCH_SHAPES) {
    for (const { key: op } of BENCH_OPS) {
      for (let round = 1; round <= repeat; round++) steps.push({ shape, op, round });
    }
  }
  return steps;
}

/**
 * 1 回を測り、結果のシートの 1 行にする。毎回 gssdbOpen_ から始める（同じ実行の中で読んだ内容を使い回さない。目録のキャッシュは効く）
 * @param {BenchState} state
 * @param {BenchStep} step
 * @return {any[]}
 */
function benchMeasure_(state, step) {
  const ss = SpreadsheetApp.openById(state.spreadsheets[step.shape]);
  const def = benchDefOf_(step.shape);
  const now = new Date(state.dataEnd);
  const open = () => gssdbOpen_(def, ss).LOG;
  const op = benchOpOf_(step, now);
  const prepared = op.prepare ? op.prepare(open) : null;
  const { result, stats } = gssdbWithStats_(() => op.run(open, prepared));
  const shape = BENCH_SHAPES.find((s) => s.key === step.shape);
  const label = BENCH_OPS.find((o) => o.key === step.op).label;
  return [state.run.name, new Date(), shape.label, label, step.round, stats.ms - stats.waitMs, stats.waitMs,
    stats.readMs, stats.writeMs, stats.convertMs, stats.rowsRead, result, stats.reads, stats.writes];
}

/**
 * 操作の中身。prepare は測らない準備（画面が覚えている行番号と版を作る）、run が測るところ（返すのは返した行の数）
 * @param {BenchStep} step
 * @param {Date} now 操作の「今」（行を並べた最後の日時）
 * @return {{ prepare?: (open: () => GssdbAnyTable) => any, run: (open: () => GssdbAnyTable, prepared: any) => number }}
 */
function benchOpOf_(step, now) {
  const shift = (/** @type {{ years?: number, months?: number, days?: number }} */ { years = 0, months = 0, days = 0 }) => {
    const d = new Date(now);
    d.setFullYear(d.getFullYear() + years, d.getMonth() + months, d.getDate() + days);
    return d;
  };
  // 直す行の週（1 年前から 1 週間）と、区画のキーを変える行の週（今と違う年になるよう、1 年と 2 週前から 1 週間）。
  // 区画のキーを変えた行はその週から出ていくので、どの回も、その週の最初の行が、まだ移していない行になる
  const fixWeek = { from: shift({ years: -1 }), to: shift({ years: -1, days: 7 }) };
  const moveWeek = { from: shift({ years: -1, days: -14 }), to: shift({ years: -1, days: -7 }) };
  const rename = (/** @type {GssdbRecord} */ r) => ({ name: `${r.name}（直した ${step.round}）` });
  const moveToNow = () => ({ start: new Date(now) });
  switch (step.op) {
    case "week": return { run: (open) => open().readRange("start", { from: shift({ days: -7 }) }).length };
    case "month": return { run: (open) => open().readRange("start", { from: shift({ months: -1 }) }).length };
    case "insert": return { run: (open) => gssdbWithScriptLock_(() => {
      const t = open();
      const records = t.readRange("start", { from: shift({ months: -1 }) });
      gssdbWriteBatch_([{ table: t, inserts: [{ id: gssdbNewId_(), recorder: "記録者1", name: `足した ${step.round}`, start: new Date(now),
        end: new Date(now.getTime() + 30 * 60 * 1000) }] }], "bench");
      return records.length;
    }) };
    case "fixByRange": return benchByRange_(fixWeek, 0, rename);
    case "fixByHint": return benchByHint_(fixWeek, 0, rename);
    case "year": return { run: (open) => open().readRange("start", {
      from: new Date(now.getFullYear() - 1, 0, 1), to: new Date(now.getFullYear(), 0, 1) }).length };
    case "moveByRange": return benchByRange_(moveWeek, 0, moveToNow);
    case "moveByHint": return benchByHint_(moveWeek, 0, moveToNow);
    default: throw new Error(`操作「${step.op}」はありません。`);
  }
}

/**
 * 「その週を読み、gssdbWriteBatch_ で直す」操作（ロックの中で、週を readRange で読み、k 番目の行を直す）
 * @param {{ from: Date, to: Date }} week
 * @param {number} k
 * @param {(record: GssdbRecord) => { [key: string]: any }} changes
 * @return {{ run: (open: () => GssdbAnyTable) => number }}
 */
function benchByRange_(week, k, changes) {
  return { run: (open) => gssdbWithScriptLock_(() => {
    const t = open();
    const records = t.readRange("start", week);
    const target = benchPick_(records, k);
    const res = gssdbWriteBatch_([{ table: t, updates: [{ id: target.id, changes: changes(target), expectedVersion: target.version }] }], "bench");
    if (!res.ok) throw new Error(`版が違いました（${target.id}）。`);
    return records.length;
  }) };
}

/**
 * 「update ＋ rowHint で直す」操作。画面が覚えている行番号と版は、測る前に（prepare で）週を読んで作る
 * @param {{ from: Date, to: Date }} week
 * @param {number} k
 * @param {(record: GssdbRecord) => { [key: string]: any }} changes
 * @return {{ prepare: (open: () => GssdbAnyTable) => GssdbRecord, run: (open: () => GssdbAnyTable, target: GssdbRecord) => number }}
 */
function benchByHint_(week, k, changes) {
  return {
    prepare: (open) => benchPick_(open().readRange("start", week), k),
    run: (open, target) => gssdbWithScriptLock_(() => {
      const res = open().update(target.id, changes(target), { expectedVersion: target.version, rowHint: target._row,
        partitionHint: target._partition, user: "bench" });
      if (!res.ok) throw new Error(`版が違いました（${target.id}）。`);
      return 0;
    }),
  };
}

/**
 * @param {GssdbRecord[]} records
 * @param {number} k
 * @return {GssdbRecord}
 */
function benchPick_(records, k) {
  if (records.length <= k) {
    throw new Error(`測る行が足りません（その週に ${records.length} 行）。totalRows を増やしてください。`);
  }
  return records[k];
}

/**
 * 「まとめ」のシートを書き直す（runName の計測の、形 × 操作ごとの全体 ms と読んだ行の中央値）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} result
 * @param {string} runName
 */
function benchWriteSummary_(result, runName) {
  const values = result.getSheetByName("結果").getDataRange().getValues();
  const headers = values[0];
  const col = (/** @type {string} */ name) => headers.indexOf(name);
  const rows = values.slice(1).filter((r) => String(r[col("計測")]) === runName);
  const median = (/** @type {number[]} */ xs) => {
    if (!xs.length) return "";
    const s = [...xs].sort((a, b) => a - b);
    return s.length % 2 ? s[(s.length - 1) / 2] : (s[s.length / 2 - 1] + s[s.length / 2]) / 2;
  };
  const block = (/** @type {string} */ title, /** @type {string} */ name) => [
    [title, ...BENCH_SHAPES.map((s) => s.label)],
    ...BENCH_OPS.map((o) => [o.label, ...BENCH_SHAPES.map((s) => median(rows
      .filter((r) => r[col("形")] === s.label && r[col("操作")] === o.label).map((r) => Number(r[col(name)]))))]),
  ];
  const out = [[`計測: ${runName}`, ...BENCH_SHAPES.map(() => "")], ...block("全体 ms（中央値）", "全体 ms"),
    BENCH_SHAPES.map(() => "").concat([""]), ...block("読んだ行（中央値）", "読んだ行")];
  const sheet = result.getSheetByName("まとめ") || result.insertSheet("まとめ");
  sheet.clear();
  sheet.getRange(1, 1, out.length, out[0].length).setValues(out);
}
