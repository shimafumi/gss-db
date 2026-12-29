/**
 * 計測: 探し方ごとに、全部を読む・索引で読む・列を先に読む速さを、本物の GAS で比べる。
 * 利用者が GAS エディタから benchScanPrepare → benchScanRun → benchScanCleanup の順に実行する（手順は bench/README.md）。
 *
 * - 「列を先に読む」は、readBy が索引の無い列で使う読み方を、値の範囲でも引けるようにしたもの（benchScanByColumn_）。
 *   gss-db の API には無いので、gss-db の中だけの関数も使う。
 * - 同じ行・同じ条件を、3 つの読み方で読む。行の並びと揃った列も、揃わない列も測る。
 * - 測る間は書かないので、索引の無い定義と、ある定義で、同じデータのシートを読む。
 * - 時間で止まって続きから進むこと・回数の上限の待ちを除くことは、benchShapes.js と同じ（列・作成日時などの部品も共有する）。
 */

/** 既定の値（変え方は benchShapes.js と同じ） */
const BENCH_SCAN_DEFAULTS = Object.freeze({
  sizes: Object.freeze([3000, 10000, 62720]),   // 行の数（区画の表は、全部の区画の合計）
  months: 36,
  batchRows: 5000,
  repeat: 3,
  budgetMs: 270 * 1000,
  quotaPerMinute: 55,
});

const BENCH_SCAN_STATE_KEY = "GSSDB_BENCH_SCAN_STATE";

/** 1 つの親に付く子の行の数・行を取るときに、間の行ごとまとめて読む隙間の行の数 */
const BENCH_SCAN_CHILDREN = 8;
const BENCH_SCAN_MAX_GAP = 10;

const BENCH_SCAN_FORMS = Object.freeze([
  { key: "single", label: "区画なし" },
  { key: "partition", label: "区画あり（年）" },
]);

const BENCH_SCAN_METHODS = Object.freeze([
  { key: "full", label: "索引なし" },
  { key: "index", label: "索引" },
  { key: "scan", label: "列を先に読む" },
]);

const BENCH_SCAN_QUERIES = Object.freeze([
  { key: "weekRecent", column: "start", label: "最近 1 週間" },
  { key: "weekOld", column: "start", label: "1 年前の 1 週間" },
  { key: "parentRecent", column: "parentId", label: "新しい親の子" },
  { key: "parentOld", column: "parentId", label: "古い親の子（後から足した子あり）" },
  { key: "scattered", column: "requestId", label: "全体に散らばった値" },
]);

const BENCH_SCAN_HEADERS = Object.freeze([
  "計測", "日時", "行数", "形", "探し方", "読み方", "回", "全体 ms", "待ち ms", "読み ms", "読みの回数", "返した行",
]);

/**
 * @typedef {{ sizes: number[], months: number, batchRows: number, repeat: number, budgetMs: number, quotaPerMinute: number }} BenchScanOptions
 * @typedef {{ key: string, size: number, form: string, id: string, inserted: number, indexed: boolean }} BenchScanTarget
 * @typedef {{ options: BenchScanOptions, dataEnd: string, targets: BenchScanTarget[], resultId: string, runCount: number,
 *   run: { name: string, repeat: number, next: number } | null }} BenchScanState
 * @typedef {{ target: number, query: string, method: string, round: number }} BenchScanStep
 */

/**
 * 行数 × 形ごとのスプレッドシートを作り、行と索引を用意する（何度実行しても続きから進む）
 * @param {Partial<BenchScanOptions>} [options] 最初の実行のものを使う
 * @return {string[]} 進み具合
 */
function benchScanPrepare(options = {}) {
  const started = Date.now();
  const state = benchScanLoadState_() || benchScanCreate_(/** @type {any} */ ({ ...BENCH_SCAN_DEFAULTS, ...options }));
  const o = state.options;
  gssdbWithQuotaWait_(o.quotaPerMinute, () => {
    let wrote = false;
    for (const target of state.targets) {
      const ss = SpreadsheetApp.openById(target.id);
      while (target.inserted < target.size || !target.indexed) {
        if (wrote && Date.now() - started >= o.budgetMs) return;
        if (target.inserted < target.size) {
          const to = Math.min(target.inserted + o.batchRows, target.size);
          const records = [];
          for (let i = target.inserted; i < to; i++) records.push(benchScanRecord_(state, target.size, i));
          gssdbWithScriptLock_(() => gssdbOpen_(benchScanDefOf_(target.form, false), ss).ITEM.insertMany(records, "bench"));
          target.inserted = to;
        } else {
          gssdbPrepareDb_(benchScanDefOf_(target.form, true), { spreadsheet: ss });
          target.indexed = true;
        }
        benchScanSaveState_(state);
        wrote = true;
      }
    }
  });
  const lines = state.targets.map((t) => `${t.key}: ${t.inserted} / ${t.size} 行${t.indexed ? "（索引も済み）" : ""}`);
  lines.push(benchScanPrepared_(state) ? "準備ができました。benchScanRun を実行してください。" : "まだ途中です。もう一度 benchScanPrepare を実行してください。");
  Logger.log(lines.join("\n"));
  return lines;
}

/**
 * 全部の組み合わせを測り、結果のシートに書く（何度実行しても続きから進む）。終わったら「まとめ」を作る
 * @param {{ repeat?: number, budgetMs?: number }} [options]
 * @return {string[]} 進み具合
 */
function benchScanRun(options = {}) {
  const started = Date.now();
  const state = benchScanLoadState_();
  if (!state || !benchScanPrepared_(state)) {
    throw new Error("先に benchScanPrepare を、最後まで実行してください。");
  }
  const budgetMs = options.budgetMs ?? state.options.budgetMs;
  if (!state.run || state.run.next >= benchScanSteps_(state).length) {
    state.runCount++;
    state.run = { name: `第 ${state.runCount} 回`, repeat: options.repeat ?? state.options.repeat, next: 0 };
    benchScanSaveState_(state);
  }
  const steps = benchScanSteps_(state);
  const result = SpreadsheetApp.openById(state.resultId);
  const sheet = result.getSheetByName("結果");
  gssdbWithQuotaWait_(state.options.quotaPerMinute, () => {
    let measured = false;
    while (state.run.next < steps.length) {
      if (measured && Date.now() - started >= budgetMs) return;
      const row = benchScanMeasure_(state, steps[state.run.next]);
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
      state.run.next++;
      benchScanSaveState_(state);
      measured = true;
    }
  });
  const done = state.run.next >= steps.length;
  if (done) benchScanWriteSummary_(result, state);
  const lines = [`${state.run.next} / ${steps.length} 回を測りました。`,
    done ? `終わりました。結果: ${result.getUrl()}` : "まだ途中です。もう一度 benchScanRun を実行してください。"];
  Logger.log(lines.join("\n"));
  return lines;
}

/**
 * データのスプレッドシートをゴミ箱に入れ、進み具合を消す。結果のスプレッドシートは残す
 * @return {string[]}
 */
function benchScanCleanup() {
  const state = benchScanLoadState_();
  if (!state) return ["片づけるものはありません。"];
  for (const { id } of state.targets) DriveApp.getFileById(id).setTrashed(true);
  PropertiesService.getScriptProperties().deleteProperty(BENCH_SCAN_STATE_KEY);
  const lines = [`データのスプレッドシートをゴミ箱に入れました。結果は残しています: ${SpreadsheetApp.openById(state.resultId).getUrl()}`];
  Logger.log(lines.join("\n"));
  return lines;
}

// ---------- ここから下は、このファイルの中だけで使う ----------

/**
 * @param {string} form
 * @param {boolean} indexed 探し方で使う列に索引を付けるか
 * @return {GssdbDef}
 */
function benchScanDefOf_(form, indexed) {
  /** @type {GssdbTableDef} */
  const table = {
    sheetName: "items",
    versioned: true,
    system: { id: { generate: "none", type: "number" } },
    columns: [
      { key: "parentId", name: "parent_id", type: "number" },
      { key: "requestId", name: "request_id", type: "number" },
      ...BENCH_COLUMNS.filter((c) => c.key !== "recorder" && c.key !== "end").map((c) => ({ ...c })),
    ],
    ...BENCH_STAMPS,
  };
  if (form === "partition") {
    table.partition = { column: "start", key: (v) => String(v.getFullYear()) };
  }
  if (indexed) {
    table.indexes = [...new Set(BENCH_SCAN_QUERIES.map((q) => q.column))].map((column) => ({ column }));
  }
  return { tables: { ITEM: table }, cache: { prefix: `gssdb-bench-scan:${form}:` } };
}

/**
 * @param {number} size
 * @return {number} 親の数
 */
function benchScanParents_(size) {
  return Math.floor(size / BENCH_SCAN_CHILDREN);
}

/**
 * i 番目の行の親。子はふつう親ごとに続けて並ぶが、10 行に 1 行は、親の数の 1/4 だけ前の親に後から足した子にする
 * @param {number} size
 * @param {number} i
 * @return {number}
 */
function benchScanParentOf_(size, i) {
  const parent = Math.floor(i / BENCH_SCAN_CHILDREN) + 1;
  return i % 10 === 9 ? Math.max(1, parent - Math.floor(benchScanParents_(size) / 4)) : parent;
}

/**
 * i 番目の行。開始は足した順に、「今日までの months か月」に均等に並べる
 * @param {BenchScanState} state
 * @param {number} size
 * @param {number} i
 * @return {{ [key: string]: any }}
 */
function benchScanRecord_(state, size, i) {
  const end = new Date(state.dataEnd);
  const begin = new Date(end);
  begin.setMonth(begin.getMonth() - state.options.months);
  const start = new Date(Math.floor((begin.getTime() + ((end.getTime() - begin.getTime()) / size) * (i + 0.5)) / 60000) * 60000);
  return { id: i + 1, parentId: benchScanParentOf_(size, i), requestId: (i % benchScanParents_(size)) + 1, name: `作業${i + 1}`,
    start, createdAt: start };
}

/**
 * 探し方の条件（列の値の範囲。1 つの値を探すときは、その値から次の値まで）
 * @param {BenchScanState} state
 * @param {number} size
 * @param {string} query
 * @return {{ column: string, from: any, to: any }}
 */
function benchScanCondition_(state, size, query) {
  const { column } = BENCH_SCAN_QUERIES.find((q) => q.key === query);
  const day = (/** @type {number} */ years, /** @type {number} */ days) => {
    const d = new Date(state.dataEnd);
    d.setFullYear(d.getFullYear() + years, d.getMonth(), d.getDate() + days);
    return d;
  };
  const one = (/** @type {number} */ value) => ({ column, from: value, to: value + 1 });
  const parents = benchScanParents_(size);
  switch (query) {
    case "weekRecent": return { column, from: day(0, -7), to: undefined };
    case "weekOld": return { column, from: day(-1, 0), to: day(-1, 7) };
    case "parentRecent": return one(parents - 1);
    case "parentOld": {
      // 後から足した子（親の数の 1/4 だけ後ろの行）がある親を選ぶ
      let parent = Math.floor(parents / 3);
      const lateStart = () => (parent + Math.floor(parents / 4) - 1) * BENCH_SCAN_CHILDREN;
      while (!Array.from({ length: BENCH_SCAN_CHILDREN }, (_, k) => lateStart() + k).some((i) => i % 10 === 9)) parent++;
      return one(parent);
    }
    case "scattered": return one(Math.floor(parents / 2));
    default: throw new Error(`探し方「${query}」はありません。`);
  }
}

/**
 * 区画の目録・索引の案内がキャッシュに無いと、最初の読み方だけ回数が多くなるので、測る前に読んでおく
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} form
 */
function benchScanWarm_(ss, form) {
  gssdb_loadGuides_(gssdb_leafTables_([gssdbOpen_(benchScanDefOf_(form, true), ss).ITEM]), []);
}

/**
 * 1 つの読み方で読む
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} form
 * @param {string} method
 * @param {{ column: string, from: any, to: any }} condition
 * @return {GssdbRecord[]}
 */
function benchScanRead_(ss, form, method, { column, from, to }) {
  const table = gssdbOpen_(benchScanDefOf_(form, method === "index"), ss).ITEM;
  return method === "scan" ? benchScanByColumn_(table, column, from, to) : table.readRange(column, { from, to });
}

/**
 * 条件の列と削除の列だけを先に読み、合う行だけを取る。見出しで 1 回・列で 1 回・行で 1 回
 * （列と行の間に行が動いたかは確かめない。計測の間は書かないため）
 * @param {GssdbAnyTable} table
 * @param {string} column 数値か日時の列
 * @param {any} from
 * @param {any} to
 * @return {GssdbRecord[]}
 */
function benchScanByColumn_(table, column, from, to) {
  const leaves = benchScanLeaves_(table, column, from, to);
  gssdb_loadHeaders_(leaves);
  const cellOf = (/** @type {any} */ v) => (v instanceof Date ? gssdbDateToSerial_(v) : v);
  const low = cellOf(from);
  const high = to === undefined ? Infinity : cellOf(to);
  const scans = leaves.map((leaf) => {
    const top = 2;
    const layout = leaf.layout_();
    const ranges = [column, GSSDB_DELETED_KEY].map((key) => {
      const letter = gssdbColumnLetter_(layout[key] + 1);
      return leaf.rangeName_(`${letter}${top}:${letter}`);
    });
    return { table: leaf, top, ranges };
  });
  const cells = gssdb_batchGetMany_(scans);
  const reads = scans.map(({ table: leaf, top }, i) => {
    const [values, deleted] = cells[i];
    /** @type {{ top: number, bottom: number }[]} */
    const rows = [];
    values.forEach((v, k) => {
      const value = (v || [])[0];
      if (typeof value !== "number" || value < low || value >= high || leaf.isDeletedCell_((deleted[k] || [])[0])) return;
      const last = rows[rows.length - 1];
      if (last && top + k - last.bottom - 1 <= BENCH_SCAN_MAX_GAP) last.bottom = top + k;
      else rows.push({ top: top + k, bottom: top + k });
    });
    const right = gssdbColumnLetter_(leaf.layout_()._width);
    return { table: leaf, rows, ranges: rows.map((r) => leaf.rangeName_(`A${r.top}:${right}${r.bottom}`)) };
  });
  const got = gssdb_batchGetMany_(reads);
  const records = reads.flatMap(({ table: leaf, rows }, i) => {
    const layout = leaf.layout_();
    return rows.flatMap((r, k) => got[i][k].flatMap((row, n) =>
      (leaf.isDeletedCell_(row[layout[GSSDB_DELETED_KEY]]) ? [] : [leaf.fromApiRow_(row, layout, r.top + n)])));
  });
  // 隙間ごと読んだ行を除き、readRange と同じ順にする
  return gssdb_pickRange_(records, column, from, to);
}

/**
 * 読む表（区画の列で探すときは、readRange と同じく key(from)〜key(to) の区画だけ）
 * @param {GssdbAnyTable} table
 * @param {string} column
 * @param {any} from
 * @param {any} to
 * @return {GssdbTable[]}
 */
function benchScanLeaves_(table, column, from, to) {
  if (!(table instanceof GssdbPartitionedTable)) return [table];
  const partition = table.def.partition;
  return table.parts_().filter((p) => column !== partition.column
    || (p.entry.key >= partition.key(from) && (to === undefined || p.entry.key <= partition.key(to)))).map((p) => p.leaf);
}

/**
 * @param {BenchScanOptions} options
 * @return {BenchScanState}
 */
function benchScanCreate_(options) {
  const create = (/** @type {string} */ name) => {
    const ss = SpreadsheetApp.create(name);
    ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
    return ss;
  };
  const targets = options.sizes.flatMap((size) => BENCH_SCAN_FORMS.map(({ key: form, label }) => {
    const ss = create(`gss-db 読み方の計測（${size} 行・${label}）`);
    gssdbPrepareDb_(benchScanDefOf_(form, false), { spreadsheet: ss });
    return { key: `${size} 行・${label}`, size, form, id: ss.getId(), inserted: 0, indexed: false };
  }));
  const result = create("gss-db 読み方の計測の結果");
  const sheet = result.insertSheet("結果");
  sheet.getRange(1, 1, 1, BENCH_SCAN_HEADERS.length).setValues([[...BENCH_SCAN_HEADERS]]);
  sheet.setFrozenRows(1);
  const state = { options, dataEnd: new Date().toISOString(), targets, resultId: result.getId(), runCount: 0, run: null };
  benchScanSaveState_(state);
  return state;
}

/** @return {BenchScanState|null} */
function benchScanLoadState_() {
  const text = PropertiesService.getScriptProperties().getProperty(BENCH_SCAN_STATE_KEY);
  return text ? JSON.parse(text) : null;
}

/** @param {BenchScanState} state */
function benchScanSaveState_(state) {
  PropertiesService.getScriptProperties().setProperty(BENCH_SCAN_STATE_KEY, JSON.stringify(state));
}

/** @param {BenchScanState} state */
function benchScanPrepared_(state) {
  return state.targets.every((t) => t.inserted >= t.size && t.indexed);
}

/**
 * 測る順。時間帯による揺れや、続けて読むことの影響が 1 つの読み方に偏らないよう、同じ条件の 3 つの読み方を続けて測り、
 * 始める読み方を回ごとにずらす
 * @param {BenchScanState} state
 * @return {BenchScanStep[]}
 */
function benchScanSteps_(state) {
  /** @type {BenchScanStep[]} */
  const steps = [];
  for (let round = 1; round <= state.run.repeat; round++) {
    state.targets.forEach((_, target) => {
      for (const { key: query } of BENCH_SCAN_QUERIES) {
        BENCH_SCAN_METHODS.forEach((_m, k) => {
          steps.push({ target, query, method: BENCH_SCAN_METHODS[(k + round - 1) % BENCH_SCAN_METHODS.length].key, round });
        });
      }
    });
  }
  return steps;
}

/**
 * @param {BenchScanState} state
 * @param {BenchScanStep} step
 * @return {any[]}
 */
function benchScanMeasure_(state, step) {
  const target = state.targets[step.target];
  const ss = SpreadsheetApp.openById(target.id);
  const condition = benchScanCondition_(state, target.size, step.query);
  benchScanWarm_(ss, target.form);
  const { result, stats } = gssdbWithStats_(() => benchScanRead_(ss, target.form, step.method, condition));
  return [state.run.name, new Date(), target.size, BENCH_SCAN_FORMS.find((f) => f.key === target.form).label,
    BENCH_SCAN_QUERIES.find((q) => q.key === step.query).label, BENCH_SCAN_METHODS.find((m) => m.key === step.method).label, step.round,
    stats.ms - stats.waitMs, stats.waitMs, stats.readMs, stats.reads, result.length];
}

/**
 * 「まとめ」のシートを書き直す（今の計測の、行数 × 形 × 探し方ごとに、読み方の全体 ms の中央値・いちばん速い読み方・返した行）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} result
 * @param {BenchScanState} state
 */
function benchScanWriteSummary_(result, state) {
  const [headers, ...values] = result.getSheetByName("結果").getDataRange().getValues();
  const col = (/** @type {string} */ name) => headers.indexOf(name);
  const rows = values.filter((r) => String(r[col("計測")]) === state.run.name);
  const labels = BENCH_SCAN_METHODS.map((m) => m.label);
  /** @type {any[][]} */
  const out = [["行数", "形", "探し方", ...labels.map((l) => `${l}（全体 ms）`), "いちばん速い", "返した行"]];
  for (const { size, form } of state.targets) {
    const formLabel = BENCH_SCAN_FORMS.find((f) => f.key === form).label;
    for (const { label: query } of BENCH_SCAN_QUERIES) {
      const same = rows.filter((r) => Number(r[col("行数")]) === size && r[col("形")] === formLabel && r[col("探し方")] === query);
      const medians = labels.map((label) => {
        const ms = same.filter((r) => r[col("読み方")] === label).map((r) => Number(r[col("全体 ms")])).sort((a, b) => a - b);
        const mid = Math.floor(ms.length / 2);
        return ms.length % 2 ? ms[mid] : (ms[mid - 1] + ms[mid]) / 2;
      });
      // 読み方で行の数が違えば、読み方の誤りなので、速さを比べる前に分かるように出す
      const counts = [...new Set(same.map((r) => Number(r[col("返した行")])))];
      out.push([size, formLabel, query, ...medians, labels[medians.indexOf(Math.min(...medians))],
        counts.length === 1 ? counts[0] : `読み方で違う: ${counts.join("・")}`]);
    }
  }
  const sheet = result.getSheetByName("まとめ") || result.insertSheet("まとめ");
  sheet.clear();
  sheet.getRange(1, 1, out.length, out[0].length).setValues(out);
}
