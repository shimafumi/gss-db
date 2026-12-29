/**
 * 計測: 親の ID から子の行を読む・日付の範囲を読む・子を足す・子の親を変える速さを、索引の無い表と、索引のある表で比べる。
 * 利用者が GAS エディタから benchLookupPrepare → benchLookupRun → benchLookupCleanup の順に実行する（手順は bench/README.md）。
 *
 * - 書く操作も測るので、表の形ごとにスプレッドシートを分ける。
 * - 見出しと区画の目録の読み込みは、どの読み方でも測る前に済ませる。
 * - 子の並び（親ごとにほぼ続き、10 行に 1 行は後から足した子）は、benchScan.js の部品を使う。
 */

/** 既定の値（変え方は benchShapes.js と同じ） */
const BENCH_LOOKUP_DEFAULTS = Object.freeze({
  sizes: Object.freeze([3000, 30000]),   // 子の表 1 つの行の数（子の表は 2 つ）
  months: 36,
  batchRows: 5000,
  repeat: 5,
  budgetMs: 270 * 1000,
  quotaPerMinute: 55,
});

const BENCH_LOOKUP_STATE_KEY = "GSSDB_BENCH_LOOKUP_STATE";

/** 「100 件足す」で足す行の数（索引のある表では、足すたびに、まとめて索引に入れる処理が走る数） */
const BENCH_LOOKUP_MANY = 100;

/** 表の形（スプレッドシートを分ける単位）。uuid: 親と子の ID が UUID か（ほかは連番の数値） */
const BENCH_LOOKUP_FORMS = Object.freeze([
  { key: "scan", label: "索引なし", indexed: false, partition: false, uuid: false },
  { key: "index", label: "索引", indexed: true, partition: false, uuid: false },
  { key: "both", label: "区画と索引", indexed: true, partition: true, uuid: false },
  { key: "uuid", label: "索引・UUID", indexed: true, partition: false, uuid: true },
]);

/** 読み方。cold: 索引の案内がキャッシュに無いとき（ふだんはある） */
const BENCH_LOOKUP_METHODS = Object.freeze([
  { key: "scan", form: "scan", cold: false, label: "索引なし" },
  { key: "index", form: "index", cold: false, label: "索引" },
  { key: "indexCold", form: "index", cold: true, label: "索引（案内がキャッシュに無い）" },
  { key: "both", form: "both", cold: false, label: "区画と索引" },
  { key: "uuid", form: "uuid", cold: false, label: "索引・UUID" },
]);

const BENCH_LOOKUP_OPS = Object.freeze([
  { key: "readNew", label: "新しい親の子を読む（2 つの表）", methods: ["scan", "index", "indexCold", "both", "uuid"] },
  { key: "readOld", label: "古い親の子を読む（2 つの表）", methods: ["scan", "index", "indexCold", "both", "uuid"] },
  { key: "weekNew", label: "最近 1 週間を読む", methods: ["scan", "index", "indexCold", "both"] },
  { key: "weekOld", label: "1 年前の 1 週間を読む", methods: ["scan", "index", "indexCold", "both"] },
  { key: "insertOne", label: "子を 1 件足す", methods: ["scan", "index", "indexCold", "both", "uuid"] },
  { key: "insertMany", label: `子を ${BENCH_LOOKUP_MANY} 件足す`, methods: ["scan", "index", "both"] },
  { key: "move", label: "子の親を変える（rowHint あり）", methods: ["scan", "index", "both"] },
]);

const BENCH_LOOKUP_HEADERS = Object.freeze([
  "計測", "日時", "行数", "操作", "読み方", "回", "全体 ms", "待ち ms", "読み ms", "書き ms", "読みの回数", "書きの回数", "読んだ行", "返した行",
]);

/**
 * @typedef {{ sizes: number[], months: number, batchRows: number, repeat: number, budgetMs: number,
 *   quotaPerMinute: number }} BenchLookupOptions
 * @typedef {{ size: number, form: string, id: string, inserted: number[], indexed: boolean }} BenchLookupTarget
 *   inserted: 子の表ごとの、書いた行の数
 * @typedef {{ options: BenchLookupOptions, dataEnd: string, targets: BenchLookupTarget[], resultId: string, runCount: number, written: number,
 *   run: { name: string, repeat: number, next: number } | null }} BenchLookupState
 *   written: これまでに測った回の数（書く操作の相手の行・親を、回ごとに変えるため）
 * @typedef {{ size: number, op: string, method: string, round: number }} BenchLookupStep
 */

/**
 * 行数 × 表の形ごとのスプレッドシートを作り、行と索引を用意する（何度実行しても続きから進む）
 * @param {Partial<BenchLookupOptions>} [options] 最初の実行のものを使う
 * @return {string[]} 進み具合
 */
function benchLookupPrepare(options = {}) {
  const started = Date.now();
  const state = benchLookupLoadState_() || benchLookupCreate_(/** @type {any} */ ({ ...BENCH_LOOKUP_DEFAULTS, ...options }));
  const o = state.options;
  gssdbWithQuotaWait_(o.quotaPerMinute, () => {
    let wrote = false;
    for (const target of state.targets) {
      const ss = SpreadsheetApp.openById(target.id);
      while (!target.indexed) {
        if (wrote && Date.now() - started >= o.budgetMs) return;
        const at = target.inserted.findIndex((n) => n < target.size);
        const tables = benchLookupTables_(target.form, ss, false);
        if (at >= 0) {
          const from = target.inserted[at];
          const to = Math.min(from + o.batchRows, target.size);
          const records = [];
          for (let i = from; i < to; i++) {
            records.push(benchLookupRecord_(target.form, benchScanParentOf_(target.size, i), i, benchLookupStart_(state, target.size, i)));
          }
          tables[at].insertMany(records, "bench");
          target.inserted[at] = to;
        } else {
          if (benchLookupFind_(BENCH_LOOKUP_FORMS, target.form).indexed) gssdbPrepareDb_(benchLookupDefOf_(target.form), { spreadsheet: ss });
          target.indexed = true;
        }
        benchLookupSaveState_(state);
        wrote = true;
      }
    }
  });
  const lines = state.targets.map((t) => `${t.size} 行・${benchLookupFind_(BENCH_LOOKUP_FORMS, t.form).label}: ${t.inserted.join("・")} 行${t.indexed ? "（済み）" : ""}`);
  lines.push(benchLookupPrepared_(state) ? "準備ができました。benchLookupRun を実行してください。" : "まだ途中です。もう一度 benchLookupPrepare を実行してください。");
  Logger.log(lines.join("\n"));
  return lines;
}

/**
 * 全部の組み合わせを測り、結果のシートに書く（何度実行しても続きから進む）。終わったら「まとめ」を作り、実行ログにも出す
 * @param {{ repeat?: number, budgetMs?: number }} [options]
 * @return {string[]} 進み具合
 */
function benchLookupRun(options = {}) {
  const started = Date.now();
  const state = benchLookupLoadState_();
  if (!state || !benchLookupPrepared_(state)) {
    throw new Error("先に benchLookupPrepare を、最後まで実行してください。");
  }
  const budgetMs = options.budgetMs ?? state.options.budgetMs;
  if (!state.run || state.run.next >= benchLookupSteps_(state).length) {
    state.runCount++;
    state.run = { name: `第 ${state.runCount} 回`, repeat: options.repeat ?? state.options.repeat, next: 0 };
    benchLookupSaveState_(state);
  }
  const steps = benchLookupSteps_(state);
  const result = SpreadsheetApp.openById(state.resultId);
  const sheet = result.getSheetByName("結果");
  gssdbWithQuotaWait_(state.options.quotaPerMinute, () => {
    let measured = false;
    while (state.run.next < steps.length) {
      if (measured && Date.now() - started >= budgetMs) return;
      const row = benchLookupMeasure_(state, steps[state.run.next]);
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
      state.run.next++;
      state.written++;
      benchLookupSaveState_(state);
      measured = true;
    }
  });
  const lines = [`${state.run.next} / ${steps.length} 回を測りました。`];
  if (state.run.next >= steps.length) {
    lines.push(...benchLookupWriteSummary_(result, state).map((r) => r.join(" | ")), `終わりました。結果: ${result.getUrl()}`);
  } else {
    lines.push("まだ途中です。もう一度 benchLookupRun を実行してください。");
  }
  Logger.log(lines.join("\n"));
  return lines;
}

/**
 * データのスプレッドシートをゴミ箱に入れ、進み具合を消す。結果のスプレッドシートは残す
 * @return {string[]}
 */
function benchLookupCleanup() {
  const state = benchLookupLoadState_();
  if (!state) return ["片づけるものはありません。"];
  for (const { id } of state.targets) DriveApp.getFileById(id).setTrashed(true);
  PropertiesService.getScriptProperties().deleteProperty(BENCH_LOOKUP_STATE_KEY);
  const lines = [`データのスプレッドシートをゴミ箱に入れました。結果は残しています: ${SpreadsheetApp.openById(state.resultId).getUrl()}`];
  Logger.log(lines.join("\n"));
  return lines;
}

// ---------- ここから下は、このファイルの中だけで使う ----------

/**
 * @param {string} form
 * @param {boolean} [indexed] false なら、索引のある形でも、索引の無い定義にする（準備で行をまとめて書くとき。索引は最後にDB の準備で作る）
 * @return {GssdbDef}
 */
function benchLookupDefOf_(form, indexed = true) {
  const { uuid, partition, indexed: hasIndex } = benchLookupFind_(BENCH_LOOKUP_FORMS, form);
  const tableOf = (/** @type {string} */ sheetName) => {
    /** @type {GssdbTableDef} */
    const table = {
      sheetName,
      versioned: true,
      system: { id: { generate: uuid ? "uuid" : "sequential" } },
      columns: [{ key: "parentId", name: "parent_id", type: uuid ? "text" : "number" }, ...BENCH_COLUMNS.map((c) => ({ ...c }))],
      ...BENCH_STAMPS,
    };
    if (partition) table.partition = { column: "start", key: (v) => String(v.getFullYear()) };
    if (hasIndex && indexed) table.indexes = [{ column: "parentId" }, { column: "start" }];
    return table;
  };
  return { tables: { ITEM: tableOf("items"), LINK: tableOf("links") }, cache: { prefix: `gssdb-bench-lookup:${form}:` } };
}

/**
 * @param {string} form
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {boolean} [indexed]
 * @return {GssdbAnyTable[]} 子の表（2 つ）
 */
function benchLookupTables_(form, ss, indexed) {
  const db = gssdbOpen_(benchLookupDefOf_(form, indexed), ss);
  return [db.ITEM, db.LINK];
}

/**
 * i 番目の行の開始（足した順に、「今日までの months か月」に均等に並べる）
 * @param {BenchLookupState} state
 * @param {number} size
 * @param {number} i
 * @return {Date}
 */
function benchLookupStart_(state, size, i) {
  const end = new Date(state.dataEnd);
  const begin = new Date(end);
  begin.setMonth(begin.getMonth() - state.options.months);
  return new Date(Math.floor((begin.getTime() + ((end.getTime() - begin.getTime()) / size) * (i + 0.5)) / 60000) * 60000);
}

/**
 * @param {string} form
 * @param {number} parent 親の番号
 * @param {number} i
 * @param {Date} start
 * @return {{ [key: string]: any }}
 */
function benchLookupRecord_(form, parent, i, start) {
  return { parentId: benchLookupParentId_(form, parent), recorder: `記録者${(i % 8) + 1}`, name: `作業${i + 1}`, start, end: start, createdAt: start };
}

/**
 * 親の番号 → 親の ID。UUID の形では、番号の順に並ばない、いつも同じ UUID の形の文字にする
 * @param {string} form
 * @param {number} parent
 * @return {number|string}
 */
function benchLookupParentId_(form, parent) {
  if (!benchLookupFind_(BENCH_LOOKUP_FORMS, form).uuid) return parent;
  const part = (/** @type {number} */ salt) => {
    let h = Math.imul(parent + salt, 0x9e3779b1);
    h = Math.imul(h ^ (h >>> 15), 0x85ebca6b);
    return ((h ^ (h >>> 13)) >>> 0).toString(16).padStart(8, "0");
  };
  const [a, b, c] = [part(1), part(100003), part(200003)];
  return `${a}-${b.slice(0, 4)}-4${b.slice(5)}-8${c.slice(5)}-${c}${String(parent % 10000).padStart(4, "0")}`;
}

/**
 * 読む親。新しい親は最後の 1 つ前、古い親は始めのほう（5% のところ）で、ずっと下の行に後から足した子があるもの
 * @param {number} size
 * @param {string} op
 * @return {number} 親の番号
 */
function benchLookupParent_(size, op) {
  const parents = benchScanParents_(size);
  if (op === "readNew") return parents - 1;
  const late = Math.floor(parents / 4);
  for (let parent = Math.ceil(parents * 0.05); ; parent++) {
    const first = (parent + late - 1) * BENCH_SCAN_CHILDREN;
    if (Array.from({ length: BENCH_SCAN_CHILDREN }, (_, k) => first + k).some((i) => i % 10 === 9)) return parent;
  }
}

/**
 * 読む 1 週間（to を含まない。足した行の開始は dataEnd なので、書く操作のあとでも結果は変わらない）
 * @param {BenchLookupState} state
 * @param {string} op
 * @return {{ from: Date, to: Date }}
 */
function benchLookupWeek_(state, op) {
  const day = (/** @type {number} */ years, /** @type {number} */ days) => {
    const d = new Date(state.dataEnd);
    d.setFullYear(d.getFullYear() + years, d.getMonth(), d.getDate() + days);
    return d;
  };
  return op === "weekNew" ? { from: day(0, -7), to: day(0, 0) } : { from: day(-1, 0), to: day(-1, 7) };
}

/**
 * 測る前に済ませること: 索引の案内のキャッシュ（cold なら消す）・見出しと目録の読み込み・直す行の行番号
 * @param {BenchLookupState} state
 * @param {BenchLookupStep} step
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {{ tables: GssdbAnyTable[], target: GssdbRecord|null }} tables: 測る表。target: 親を変える行（ほかの操作では null）
 */
function benchLookupReady_(state, { size, op, method }, ss) {
  const { form, cold } = benchLookupFind_(BENCH_LOOKUP_METHODS, method);
  // 準備で書いた行の ID は 1 から順に付く。読む操作の親（最後のほう・始めのほう）の子には触らない
  const target = op === "move" ? benchLookupTables_(form, ss)[0].get(Math.floor(size * 0.8) - (state.written % Math.floor(size * 0.2))) : null;
  // 測る表とは別に開いて、キャッシュだけを変える
  const others = gssdb_leafTables_(benchLookupTables_(form, ss)).filter((leaf) => leaf.indexes_.length);
  if (cold) {
    gssdb_forgetGuides_(others);
  } else if (others.length) {
    gssdb_loadGuides_(others, []);
  }
  const tables = benchLookupTables_(form, ss);
  gssdb_loadHeaders_(gssdb_leafTables_(tables));
  return { tables, target };
}

/**
 * 1 つの操作を行う（どの形の表でも、使う側の書き方は同じ）
 * @param {BenchLookupState} state
 * @param {BenchLookupStep} step
 * @param {{ tables: GssdbAnyTable[], target: GssdbRecord|null }} ready
 * @return {number} 返した（書いた）行の数
 */
function benchLookupDo_(state, { size, op, method }, { tables, target }) {
  const { form } = benchLookupFind_(BENCH_LOOKUP_METHODS, method);
  const parents = benchScanParents_(size);
  const [table] = tables;
  if (op === "readNew" || op === "readOld") {
    return benchLookupReadBy_(tables, benchLookupParentId_(form, benchLookupParent_(size, op))).flat().length;
  }
  if (op === "weekNew" || op === "weekOld") return table.readRange("start", benchLookupWeek_(state, op)).length;
  if (op === "move") {
    const parentId = Math.floor(parents / 2) + (state.written % 10);
    table.update(target.id, { parentId }, { rowHint: target._row, partitionHint: target._partition, user: "bench" });
    return 1;
  }
  // 足す先は、読む操作の親と重ならない、4 分の 1 のところの親
  const count = op === "insertMany" ? BENCH_LOOKUP_MANY : 1;
  const start = new Date(state.dataEnd);
  return table.insertMany(Array.from({ length: count },
    (_, i) => benchLookupRecord_(form, Math.floor(parents / 4) + Math.floor(i / BENCH_SCAN_CHILDREN), i, start)), "bench").length;
}

/**
 * 親の子を 2 つの表から、まとめて読む
 * @param {GssdbAnyTable[]} tables
 * @param {any} parentId
 * @return {GssdbRecord[][]}
 */
function benchLookupReadBy_(tables, parentId) {
  gssdbLoad_(tables.map((table) => ({ table, by: { parentId } })));
  return tables.map((table) => table.readBy("parentId", parentId));
}

/**
 * 測る順。時間帯による揺れが 1 つの読み方に偏らないよう、同じ操作の読み方を続けて測り、始める読み方を回ごとにずらす
 * @param {BenchLookupState} state
 * @return {BenchLookupStep[]}
 */
function benchLookupSteps_(state) {
  /** @type {BenchLookupStep[]} */
  const steps = [];
  for (let round = 1; round <= state.run.repeat; round++) {
    for (const size of state.options.sizes) {
      for (const { key: op, methods } of BENCH_LOOKUP_OPS) {
        methods.forEach((_, k) => steps.push({ size, op, method: methods[(k + round - 1) % methods.length], round }));
      }
    }
  }
  return steps;
}

/**
 * @param {BenchLookupState} state
 * @param {BenchLookupStep} step
 * @return {any[]}
 */
function benchLookupMeasure_(state, step) {
  const { form, label } = benchLookupFind_(BENCH_LOOKUP_METHODS, step.method);
  const { id } = state.targets.find((t) => t.size === step.size && t.form === form);
  const ready = benchLookupReady_(state, step, SpreadsheetApp.openById(id));
  const { result, stats } = gssdbWithStats_(() => benchLookupDo_(state, step, ready));
  return [state.run.name, new Date(), step.size, benchLookupFind_(BENCH_LOOKUP_OPS, step.op).label, label,
    step.round, stats.ms - stats.waitMs, stats.waitMs, stats.readMs, stats.writeMs, stats.reads, stats.writes, stats.rowsRead, result];
}

/**
 * 「まとめ」のシートを書き直す（今の計測の、行数 × 操作 × 読み方ごとに、全体 ms の中央値と最小〜最大・回数）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} result
 * @param {BenchLookupState} state
 * @return {any[][]} 書いた行
 */
function benchLookupWriteSummary_(result, state) {
  const [headers, ...values] = result.getSheetByName("結果").getDataRange().getValues();
  const col = (/** @type {string} */ name) => headers.indexOf(name);
  const rows = values.filter((r) => String(r[col("計測")]) === state.run.name);
  const median = (/** @type {number[]} */ sorted) => {
    const mid = Math.floor(sorted.length / 2);
    return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
  };
  /** @type {any[][]} */
  const out = [["行数", "操作", "読み方", "中央値 ms", "最小〜最大 ms", "読みの回数", "書きの回数", "読んだ行", "返した行"]];
  for (const size of state.options.sizes) {
    for (const { label: op, methods } of BENCH_LOOKUP_OPS) {
      const same = rows.filter((r) => Number(r[col("行数")]) === size && r[col("操作")] === op);
      // 読み方で行の数が違えば、索引の誤りなので、速さを比べる前に分かるように出す
      const counts = [...new Set(same.map((r) => Number(r[col("返した行")])))];
      for (const method of methods) {
        const { label } = benchLookupFind_(BENCH_LOOKUP_METHODS, method);
        const own = same.filter((r) => r[col("読み方")] === label);
        const numbers = (/** @type {string} */ name) => own.map((r) => Number(r[col(name)])).sort((a, b) => a - b);
        const ms = numbers("全体 ms");
        out.push([size, op, label, median(ms), `${ms[0]}〜${ms[ms.length - 1]}`,
          ...["読みの回数", "書きの回数", "読んだ行"].map((name) => median(numbers(name))),
          counts.length === 1 ? counts[0] : `読み方で違う: ${counts.join("・")}`]);
      }
    }
  }
  const sheet = result.getSheetByName("まとめ") || result.insertSheet("まとめ");
  sheet.clear();
  sheet.getRange(1, 1, out.length, out[0].length).setValues(out);
  return out;
}

/**
 * @param {BenchLookupOptions} options
 * @return {BenchLookupState}
 */
function benchLookupCreate_(options) {
  const create = (/** @type {string} */ name) => {
    const ss = SpreadsheetApp.create(name);
    ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
    return ss;
  };
  const targets = options.sizes.flatMap((size) => BENCH_LOOKUP_FORMS.map(({ key: form, label }) => {
    const ss = create(`gss-db 索引の計測（${size} 行・${label}）`);
    gssdbPrepareDb_(benchLookupDefOf_(form, false), { spreadsheet: ss });
    return { size, form, id: ss.getId(), inserted: [0, 0], indexed: false };
  }));
  const result = create("gss-db 索引の計測の結果");
  const sheet = result.insertSheet("結果");
  sheet.getRange(1, 1, 1, BENCH_LOOKUP_HEADERS.length).setValues([[...BENCH_LOOKUP_HEADERS]]);
  sheet.setFrozenRows(1);
  // シートに書く日時は秒までなので、読む範囲の境目がずれないよう、秒でそろえる
  const dataEnd = new Date(Math.floor(Date.now() / 1000) * 1000).toISOString();
  const state = { options, dataEnd, targets, resultId: result.getId(), runCount: 0, written: 0, run: null };
  benchLookupSaveState_(state);
  return state;
}

/** @return {BenchLookupState|null} */
function benchLookupLoadState_() {
  const text = PropertiesService.getScriptProperties().getProperty(BENCH_LOOKUP_STATE_KEY);
  return text ? JSON.parse(text) : null;
}

/** @param {BenchLookupState} state */
function benchLookupSaveState_(state) {
  PropertiesService.getScriptProperties().setProperty(BENCH_LOOKUP_STATE_KEY, JSON.stringify(state));
}

/** @param {BenchLookupState} state */
function benchLookupPrepared_(state) {
  return state.targets.every((t) => t.indexed);
}

/**
 * @template {{ key: string }} T
 * @param {ReadonlyArray<T>} items
 * @param {string} key
 * @return {T}
 */
function benchLookupFind_(items, key) {
  return items.find((x) => x.key === key);
}
