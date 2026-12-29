/**
 * 本物の GAS での検証: モックでしか確かめていないこと（Sheets API の応答・ロック・キャッシュ・表の 4 つの形の結果と回数）を、
 * 一時的なスプレッドシートで確かめる。利用者が GAS エディタから verifyRun を実行する（手順は bench/README.md）。
 *
 * - 確かめることごとに一時的なスプレッドシートを作り、合えば捨てる。合わない・エラーなら、調べられるように残す（verifyCleanup で捨てる）。
 * - 結果は、結果のスプレッドシート「gss-db 検証の結果」の「検証」のシート（1 つごとに 1 行）と実行ログに出す。
 *   4 つの形の操作の結果（JSON）は「検証の出力」のシートに出す（形の結果が合わないときに見比べるため）。
 * - 6 分の上限があるので、時間（budgetMs）で止まり、進み具合をスクリプトのプロパティに残す。もう一度実行すると続きから進む。
 * - 表の定義は、計測の関数（benchShapes.js）の架空の表「記録」を使う。
 * このファイルは gss-db を使う側のコードと同じ書き方にする（トップレベルには値だけを書く）。
 */

/** スクリプトのプロパティの、進み具合のキー */
const VERIFY_STATE_KEY = "GSSDB_VERIFY_STATE";

/** 既定の値（verifyRun の引数で変えられる） */
const VERIFY_DEFAULTS = Object.freeze({ budgetMs: 270 * 1000, quotaPerMinute: 55 });

/** 確かめること（順に実行する） */
const VERIFY_CHECKS = Object.freeze([
  { key: "openRange", label: "行の下が開いた範囲（A3:K・A8:A）の batchGet が、末尾の空行を返さない" },
  { key: "cellValues", label: "updateCells の boolean・数値、appendCells の数字に見える文字、索引のページ（JSON）が、書いたまま読める" },
  { key: "freshSheet", label: "区画を作った直後のシートに、appendCells・append で書ける" },
  { key: "lockNesting", label: "スクリプトのロックを入れ子に取れ、終わったら放す" },
  { key: "catalogCache", label: "目録を CacheService に置き・読み・消す" },
  { key: "shape:plain", label: "同じ操作の結果と回数（どれも無い）" },
  { key: "shape:partition", label: "同じ操作の結果と回数（区画だけ）" },
  { key: "shape:index", label: "同じ操作の結果と回数（索引だけ）" },
  { key: "shape:both", label: "同じ操作の結果と回数（区画と索引）" },
  { key: "shapesSame", label: "4 つの形の結果が同じ" },
  { key: "indexFallback", label: "人が行を消すと、その区画だけ全部を読む（3 回）。索引の作り直しで 2 回に戻る（区画と索引）" },
  { key: "indexFlush", label: "まだ索引に無い行がたまると、まとめて索引に入る。長いページは分かれ、範囲・値・ID で引ける（索引だけ）" },
  { key: "otherSpreadsheet", label: "区画を別のスプレッドシートに移し、DB の準備でそこに索引を作り、読み書きできる。スプレッドシートをまたいで移る更新は Error（区画と索引）" },
  { key: "gridLimit", label: "rowHint がシートの行数より大きい: partitionHint があればその区画だけを読み（1 回）、無ければ ID 列から探す（4 回）。区画の無い表も ID 列から探す" },
  { key: "sequence", label: "連番の ID: 続きの番号が付き、数値のまま読める。insertMany は読み 1・書き 2、gssdbWriteBatch_ は書き 1。索引の作り直しが番号を合わせ直す" },
  { key: "findById", label: "索引で、ID の行だけを読む（区画と索引）: get は読み 2、rowHint の無い update は読み 2・書き 1" },
  { key: "readByRows", label: "readBy で、離れた多くの行・複数の表の行だけを読む: 3 回（見出しを読んであれば 2 回）。合う行が無ければ 1 回少ない" },
  { key: "vacuum", label: "表の整理: 削除の行が無くなり、読む結果・人が足した列は同じ。索引で 2 回で読め、前の rowHint でも正しい行に書く。全部が削除の行でも取り除け、足した行の日時の表示形式が残る" },
  { key: "prepareDb", label: "DB の準備: 新しいスプレッドシートは基準の形と初期値から変更処理を順に当てる。途中で止まってもやり直せる。変更処理・列の追加・索引の作り直しが 1 回で終わる（区画と索引）" },
  { key: "clock", label: "Date.now の細かさ（計測の時間に使えるか）" },
]);

/**
 * 形ごとの Sheets API の回数（目録と索引の案内はキャッシュにある）。モックのテスト（test/shapes.test.js）と同じ値
 * readRange: 最近の範囲を読む回数。update: rowHint の update の [読み, 書き]
 */
const VERIFY_EXPECTED_CALLS = Object.freeze({
  plain: { readRange: 1, update: [1, 1] },
  partition: { readRange: 1, update: [1, 1] },
  index: { readRange: 2, update: [1, 1] },
  both: { readRange: 2, update: [1, 1] },
});

/**
 * 区画を別のスプレッドシートに移したとき（区画と索引。目録と索引の案内はキャッシュにある）の回数。モックの上の verifyRun（test/verify.test.js）と同じ値
 * readRange: 2 つのスプレッドシートにまたがる範囲（索引・行を、スプレッドシートごとに 1 回ずつ）。
 * update: 移した区画の行の、rowHint と partitionHint の update の読み込み（その行と、本体の区画の見出しで、スプレッドシートごとに 1 回）
 */
const VERIFY_EXPECTED_ACROSS = Object.freeze({ readRange: 4, update: 2 });

/** 結果のシートの見出し */
const VERIFY_RESULT_HEADERS = Object.freeze(["回", "日時", "確かめること", "結果", "中身", "残したスプレッドシート"]);

/**
 * @typedef {{ resultId: string, runCount: number, kept: string[],
 *   run: { name: string, next: number, outputs: { [shape: string]: string }, failed: number } | null }} VerifyState
 *   kept: 合わなかったので残したスプレッドシートの ID（verifyCleanup で捨てる）。outputs: 形ごとの操作の結果の要約（ハッシュ）
 * @typedef {{ create: (name: string) => GoogleAppsScript.Spreadsheet.Spreadsheet, created: string[] }} VerifyContext
 */

/**
 * 確かめることを順に実行し、結果のシートに 1 つごとに書く（何度実行しても続きから進む。終わったあとに実行すると、新しく確かめ直す）
 * @param {{ budgetMs?: number }} [options]
 * @return {string[]} 進み具合
 */
function verifyRun(options = {}) {
  const started = Date.now();
  const budgetMs = options.budgetMs ?? VERIFY_DEFAULTS.budgetMs;
  const state = verifyLoadState_() || verifyCreateState_();
  if (!state.run || state.run.next >= VERIFY_CHECKS.length) {
    state.runCount++;
    state.run = { name: `第 ${state.runCount} 回`, next: 0, outputs: {}, failed: 0 };
    verifySaveState_(state);
  }
  const result = SpreadsheetApp.openById(state.resultId);
  const sheet = result.getSheetByName("検証");
  const lines = [];
  gssdbWithQuotaWait_(VERIFY_DEFAULTS.quotaPerMinute, () => {
    let done = false;
    while (state.run.next < VERIFY_CHECKS.length) {
      if (done && Date.now() - started >= budgetMs) return;
      const check = VERIFY_CHECKS[state.run.next];
      const row = verifyOne_(state, check, result);
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
      lines.push(`${row[3]}: ${check.label}${row[4] ? `（${row[4]}）` : ""}`);
      state.run.next++;
      verifySaveState_(state);
      done = true;
    }
  });
  const finished = state.run.next >= VERIFY_CHECKS.length;
  lines.push(finished
    ? `終わりました（合わない・エラー ${state.run.failed} 件）。結果: ${result.getUrl()}`
    : `${state.run.next} / ${VERIFY_CHECKS.length} まで。もう一度 verifyRun を実行してください。`);
  Logger.log(lines.join("\n"));
  return lines;
}

/**
 * 合わなかったので残したスプレッドシートをゴミ箱に入れ、進み具合を消す（結果のスプレッドシートは残す）
 * @return {string[]}
 */
function verifyCleanup() {
  const state = verifyLoadState_();
  if (!state) {
    return ["片づけるものはありません。"];
  }
  for (const id of state.kept) {
    DriveApp.getFileById(id).setTrashed(true);
  }
  PropertiesService.getScriptProperties().deleteProperty(VERIFY_STATE_KEY);
  const lines = [`残していたスプレッドシート ${state.kept.length} 件をゴミ箱に入れました。`,
    `結果のスプレッドシートは残しています: ${SpreadsheetApp.openById(state.resultId).getUrl()}`];
  Logger.log(lines.join("\n"));
  return lines;
}

// ---------- ここから下は、このファイルの中だけで使う ----------

/** @return {VerifyState|null} */
function verifyLoadState_() {
  const text = PropertiesService.getScriptProperties().getProperty(VERIFY_STATE_KEY);
  return text ? JSON.parse(text) : null;
}

/** @param {VerifyState} state */
function verifySaveState_(state) {
  PropertiesService.getScriptProperties().setProperty(VERIFY_STATE_KEY, JSON.stringify(state));
}

/** @return {VerifyState} 結果のスプレッドシートを作った、新しい進み具合 */
function verifyCreateState_() {
  const result = SpreadsheetApp.create("gss-db 検証の結果");
  const sheet = result.insertSheet("検証");
  sheet.getRange(1, 1, 1, VERIFY_RESULT_HEADERS.length).setValues([[...VERIFY_RESULT_HEADERS]]);
  sheet.setFrozenRows(1);
  result.insertSheet("検証の出力").getRange(1, 1, 1, 3).setValues([["回", "形", "結果（JSON。長ければ右の列に続く）"]]);
  /** @type {VerifyState} */
  const state = { resultId: result.getId(), runCount: 0, kept: [], run: null };
  verifySaveState_(state);
  return state;
}

/**
 * 1 つを確かめ、結果のシートの 1 行にする。合えば作ったスプレッドシートを捨て、合わない・エラーなら残す
 * @param {VerifyState} state
 * @param {{ key: string, label: string }} check
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} result
 * @return {any[]}
 */
function verifyOne_(state, check, result) {
  /** @type {VerifyContext} */
  const ctx = {
    created: [],
    create(name) {
      const ss = SpreadsheetApp.create(`gss-db 検証（${name}）`);
      // 日付は通し番号で書くので、スプレッドシートとスクリプトのタイムゾーンをそろえる
      ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
      this.created.push(ss.getId());
      return ss;
    },
  };
  let verdict = "合う";
  let detail = "";
  try {
    detail = verifyCheck_(check.key, ctx, state, result) || "";
  } catch (e) {
    verdict = e.name === "VerifyMismatch" ? "合わない" : "エラー";
    detail = e.name === "VerifyMismatch" ? e.message : `${e.name}: ${e.message}`;
  }
  let keptUrls = "";
  if (verdict === "合う") {
    for (const id of ctx.created) DriveApp.getFileById(id).setTrashed(true);
  } else {
    state.run.failed++;
    state.kept.push(...ctx.created);
    keptUrls = ctx.created.map((id) => SpreadsheetApp.openById(id).getUrl()).join("\n");
  }
  return [state.run.name, new Date(), check.label, verdict, detail, keptUrls];
}

/**
 * cond が偽なら、合わないことを表す例外を投げる
 * @param {boolean} cond
 * @param {string} message
 */
function verifyAssert_(cond, message) {
  if (!cond) {
    const e = new Error(message);
    e.name = "VerifyMismatch";
    throw e;
  }
}

/**
 * @param {string} shape
 * @param {VerifyContext} ctx
 * @param {GssdbSystemDef} [system] 表のシステムの列（連番にするときなど）
 * @return {{ ss: GoogleAppsScript.Spreadsheet.Spreadsheet, def: GssdbDef, open: () => GssdbAnyTable }}
 */
function verifySetup_(shape, ctx, system) {
  const ss = ctx.create(shape);
  const base = benchDefOf_(shape);
  const def = system ? { ...base, tables: { ...base.tables, LOG: { ...base.tables.LOG, system } } } : base;
  gssdbPrepareDb_(def, { spreadsheet: ss });
  return { ss, def, open: () => gssdbOpen_(def, ss).LOG };
}

/**
 * @param {string|undefined} id undefined なら gss-db が付ける
 * @param {Date} start
 * @param {{ [key: string]: any }} [extra]
 */
function verifyEntry_(id, start, extra = {}) {
  // 作成日時を決めておく（insertMany は省くと今の時刻にするので、形ごとに秒がずれる）
  return { id, recorder: "記録者1", name: id, start, end: null, createdAt: new Date(2026, 0, 1), ...extra };
}

/** 月ごとに別の実行で 2 行ずつ足す月（2025-11〜2026-04。年をまたぐ） */
function verifyMonths_() {
  return [[2025, 11], [2025, 12], [2026, 1], [2026, 2], [2026, 3], [2026, 4]];
}

/**
 * 月ごとに 2 行ずつ足し（ID は「年-月a」「年-月b」）、目録をキャッシュに入れる
 * @param {() => GssdbAnyTable} open
 */
function verifySeed_(open) {
  for (const [y, m] of verifyMonths_()) {
    const key = `${y}-${String(m).padStart(2, "0")}`;
    open().insertMany([verifyEntry_(`${key}a`, new Date(y, m - 1, 5, 9)), verifyEntry_(`${key}b`, new Date(y, m - 1, 20, 9))], "verify");
  }
  open().readAll();
}

/**
 * 見出しの名前 → 列の位置（0 始まり）
 * @param {any[]} header
 * @param {string} name
 */
function verifyCol_(header, name) {
  const i = header.indexOf(name);
  verifyAssert_(i >= 0, `見出し「${name}」がありません`);
  return i;
}

/**
 * 文字列の短い要約（FNV-1a 32 ビット。形ごとの結果を、プロパティに入る大きさで比べるため）
 * @param {string} text
 * @return {string}
 */
function verifyHash_(text) {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) {
    h ^= text.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return `${h.toString(16).padStart(8, "0")}/${text.length}`;
}

/**
 * 1 つを確かめる。合わなければ verifyAssert_ で投げる
 * @param {string} key
 * @param {VerifyContext} ctx
 * @param {VerifyState} state
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} result
 * @return {string|void} 結果のシートに出す中身
 */
function verifyCheck_(key, ctx, state, result) {
  const at = (/** @type {number} */ y, /** @type {number} */ m, /** @type {number} */ d, h = 9) => new Date(y, m - 1, d, h);
  const ids = (/** @type {GssdbRecord[]} */ records) => records.map((r) => r.id).join(",");
  switch (key) {
    case "openRange": {
      const { ss, open } = verifySetup_("plain", ctx);
      open().insertMany([1, 2, 3, 4, 5].map((d) => verifyEntry_(`r${d}`, at(2026, 1, d))), "verify");
      const [tail, below] = gssdbSheetsGet_(ss.getId(), ["'records'!A3:K", "'records'!A8:A"]);
      verifyAssert_(tail.length === 4, `A3:K の行の数が ${tail.length}（4 のはず。シートの行は 1,000 行ある）`);
      verifyAssert_(below.length === 0, `A8:A の行の数が ${below.length}（0 のはず）`);
      return "A3:K は 4 行・A8:A は 0 行";
    }
    case "cellValues": {
      const { ss, open } = verifySetup_("plain", ctx);
      open().insertMany([verifyEntry_("a", at(2026, 1, 1))], "verify");
      const t = gssdbOpen_(benchDefOf_("plain"), ss).LOG;
      t.readAll();
      gssdbWriteBatch_([{ table: t, inserts: [verifyEntry_("b", at(2026, 1, 2), { name: "0123" })] }], "verify");
      const r = open();
      gssdbDeleteRecords_([{ table: r, records: r.readAll().filter((x) => x.id === "a") }]);
      const [values] = gssdbSheetsGet_(ss.getId(), ["'records'"]);
      const header = values[0];
      const rowOf = (/** @type {string} */ id) => values.find((v) => v[verifyCol_(header, "id")] === id);
      const a = rowOf("a");
      const b = rowOf("b");
      verifyAssert_(a[verifyCol_(header, "deleted")] === true, `削除の列が ${JSON.stringify(a[verifyCol_(header, "deleted")])}（true のはず）`);
      verifyAssert_(a[verifyCol_(header, "version")] === 2, `版が ${JSON.stringify(a[verifyCol_(header, "version")])}（数値の 2 のはず）`);
      verifyAssert_(b[verifyCol_(header, "name")] === "0123", `appendCells の作業名が ${JSON.stringify(b[verifyCol_(header, "name")])}（文字の "0123" のはず）`);
      const ix = verifySetup_("index", ctx);
      ix.open().insertMany([verifyEntry_("c", at(2026, 1, 3))], "verify");
      gssdbPrepareDb_(ix.def, { spreadsheet: ix.ss });
      const [index] = gssdbSheetsGet_(ix.ss.getId(), ["'_gssdb_index'"]);
      const page = index.find((r) => r[verifyCol_(index[0], "column")] === "start")[verifyCol_(index[0], "entries")];
      verifyAssert_(page === '[[46025.375,2,"c"]]', `索引のページが ${JSON.stringify(page)}（文字の [[46025.375,2,"c"]] のはず）`);
      return `削除 true・版 2・作業名 "0123"・索引のページ ${page}`;
    }
    case "freshSheet": {
      const { open } = verifySetup_("partition", ctx);
      const t = open();
      t.readAll();
      gssdbWriteBatch_([{ table: t, inserts: [verifyEntry_("x", at(2027, 1, 1))] }], "verify");   // 区画 2027 を作って appendCells
      open().insertMany([verifyEntry_("y", at(2028, 1, 1))], "verify");                            // 区画 2028 を作って append
      const got = ids(open().readAll());
      verifyAssert_(got === "x,y", `読んだ行が ${got}（x,y のはず）`);
      return "";
    }
    case "lockNesting": {
      const inner = gssdbWithScriptLock_(() => gssdbWithScriptLock_(() => "inner", 10000), 10000);
      verifyAssert_(inner === "inner", `入れ子の結果が ${inner}`);
      const lock = LockService.getScriptLock();
      verifyAssert_(lock.tryLock(1000), "終わったあとにロックを取れません（放していない）");
      lock.releaseLock();
      return "";
    }
    case "catalogCache": {
      const { ss, def, open } = verifySetup_("partition", ctx);
      open().insertMany([verifyEntry_("x", at(2026, 1, 1))], "verify");
      open().readAll();
      const cacheKey = `${def.cache.prefix}${ss.getId()}:_gssdb_catalog`;
      verifyAssert_(!!CacheService.getScriptCache().get(cacheKey), "読んだあとに目録がキャッシュにありません");
      gssdbClearCache_(gssdbOpen_(def, ss));
      verifyAssert_(!CacheService.getScriptCache().get(cacheKey), "gssdbClearCache_ のあとも目録がキャッシュにあります");
      return "";
    }
    case "shape:plain":
    case "shape:partition":
    case "shape:index":
    case "shape:both": {
      const shape = key.slice("shape:".length);
      const { out, calls } = verifyScenario_(shape, ctx);
      const json = JSON.stringify(out);
      state.run.outputs[shape] = verifyHash_(json);
      const sheet = result.getSheetByName("検証の出力");
      const chunks = json.match(/[\s\S]{1,40000}/g) || [""];
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, chunks.length + 2).setValues([[state.run.name, shape, ...chunks]]);
      const expected = VERIFY_EXPECTED_CALLS[shape];
      verifyAssert_(JSON.stringify(calls) === JSON.stringify(expected), `回数が ${JSON.stringify(calls)}（${JSON.stringify(expected)} のはず）`);
      return `結果 ${state.run.outputs[shape]}・回数 ${JSON.stringify(calls)}`;
    }
    case "shapesSame": {
      const outputs = BENCH_SHAPES.map(({ key: shape }) => `${shape}: ${state.run.outputs[shape] || "（無い）"}`);
      verifyAssert_(new Set(BENCH_SHAPES.map(({ key: shape }) => state.run.outputs[shape])).size === 1,
        `${outputs.join("、")}（「検証の出力」のシートで見比べる）`);
      return outputs[0];
    }
    case "indexFallback": {
      const { ss, def, open } = verifySetup_("both", ctx);
      verifySeed_(open);
      gssdbPrepareDb_(def, { spreadsheet: ss });   // まだ索引に無い行が動いても、読む行は合うので、全部を索引に入れておく
      const range = { from: at(2026, 3, 1), to: at(2026, 4, 10) };
      open().readRange("start", range);   // 目録と索引の案内をキャッシュに入れる
      ss.getSheetByName("records_2026").deleteRow(3);   // 人が上の行を消す（2026-01b）
      const broken = gssdbWithStats_(() => ids(open().readRange("start", range)));
      verifyAssert_(broken.result === "2026-03a,2026-03b,2026-04a", `読んだ行が ${broken.result}`);
      verifyAssert_(broken.stats.reads === 3, `読み込みが ${broken.stats.reads} 回（索引が合わないと分かって全部を読む 3 回のはず）`);
      gssdbRebuildIndexes_(def, { spreadsheet: ss });
      open().readRange("start", range);
      const fixed = gssdbWithStats_(() => ids(open().readRange("start", range)));
      verifyAssert_(fixed.result === broken.result && fixed.stats.reads === 2, `作り直したあと: ${fixed.result}・${fixed.stats.reads} 回（2 回のはず）`);
      return "3 回 → 作り直して 2 回";
    }
    case "indexFlush": {
      const { ss, open } = verifySetup_("index", ctx);
      const hour = (/** @type {number} */ i) => at(2026, 1, 1, i);
      const rows = (/** @type {number} */ from, /** @type {number} */ to) => Array.from({ length: to - from }, (_, k) => verifyEntry_(`r${from + k}`, hour(from + k)));
      const lastRow = () => {
        const [, ...values] = gssdbSheetsGet_(ss.getId(), ["'_gssdb_index'"])[0];
        return JSON.parse(values.find((r) => r[0] === "records" && !r[1])[4]).last_row;
      };
      open().insertMany(rows(0, 60), "verify");
      verifyAssert_(lastRow() === 1, `60 行足したあとの、索引に載せた最後の行が ${lastRow()}（1 のはず）`);
      const flushed = gssdbWithStats_(() => open().insertMany(rows(60, 120), "verify"));
      verifyAssert_(lastRow() === 121, `120 行足したあとの、索引に載せた最後の行が ${lastRow()}（121 のはず）`);
      open().insertMany(rows(120, 1200), "verify");
      const pages = gssdbSheetsGet_(ss.getId(), ["'_gssdb_index'!A2:D"])[0].filter((r) => r[1] === "start");
      verifyAssert_(pages.length > 1 && pages.some((r) => typeof r[2] === "number"), `開始のページが ${pages.length} 個（分かれて、from が数値のはず）`);
      const got = [ids(open().readRange("start", { from: hour(100), to: hour(103) })), ids(open().readBy("start", hour(1100))), String(open().get("r700").name)];
      verifyAssert_(got.join("／") === "r100,r101,r102／r1100／r700", `読んだ行が ${got.join("／")}`);
      open().update("r5", { start: hour(1100) }, { user: "verify" });
      const same = ids(open().readBy("start", hour(1100)));
      verifyAssert_(same === "r5,r1100", `開始を変えたあとに読んだ行が ${same}（r5,r1100 のはず）`);
      return `索引に入れた回の 読み ${flushed.stats.reads}・書き ${flushed.stats.writes}`;
    }
    case "otherSpreadsheet": {
      const { ss, def, open } = verifySetup_("both", ctx);
      verifySeed_(open);
      const other = ctx.create("過去の区画");
      const src = ss.getSheetByName("records_2025");
      const values = src.getDataRange().getValues();
      other.insertSheet("records_2025").getRange(1, 1, values.length, values[0].length).setValues(values);
      ss.deleteSheet(src);
      const catalog = ss.getSheetByName("_gssdb_catalog");
      const rows = catalog.getDataRange().getValues();
      const row = rows.findIndex((r) => String(r[1]) === "2025") + 1;
      catalog.getRange(row, 3, 1, 1).setValues([[other.getId()]]);
      gssdbPrepareDb_(def, { spreadsheet: ss });
      const index = other.getSheetByName("_gssdb_index");
      verifyAssert_(!!index, "別のスプレッドシートに「_gssdb_index」がありません");
      const entries = index.getDataRange().getValues().slice(1).filter((r) => r[0] === "records_2025").length;
      verifyAssert_(entries === 3, `別のスプレッドシートの索引の行が ${entries}（ID・開始のページと、最後の行の記録の 3 のはず）`);
      const across = { from: at(2025, 12, 1), to: at(2026, 2, 1) };
      const got = ids(open().readRange("start", across));   // DB の準備で消えた目録と索引の案内を、ここでキャッシュに入れる
      verifyAssert_(got === "2025-12a,2025-12b,2026-01a,2026-01b", `読んだ行が ${got}`);
      // またがる readRange: 索引・行を、それぞれスプレッドシートごとに 1 回
      const read = gssdbWithStats_(() => ids(open().readRange("start", across)));
      verifyAssert_(read.result === got && read.stats.reads === VERIFY_EXPECTED_ACROSS.readRange,
        `またがる readRange: ${read.result}・${read.stats.reads} 回（${VERIFY_EXPECTED_ACROSS.readRange} 回のはず）`);
      // 移した区画の行を、rowHint と partitionHint で直す
      const target = open().get("2025-11a");
      verifyAssert_(target._partition === "2025", `移した区画の行の _partition が ${target._partition}`);
      const hinted = gssdbWithStats_(() => open().update(target.id, { name: "区画を移した行" },
        { expectedVersion: target.version, rowHint: target._row, partitionHint: target._partition, user: "verify" }));
      verifyAssert_(hinted.result.ok && hinted.stats.reads === VERIFY_EXPECTED_ACROSS.update,
        `rowHint と partitionHint の update: ${hinted.stats.reads} 回（${VERIFY_EXPECTED_ACROSS.update} 回のはず）`);
      const res = open().update("2025-11b", { name: "直した" }, { user: "verify" });
      verifyAssert_(res.ok && open().get("2025-11b").name === "直した" && open().get(target.id).name === "区画を移した行",
        "別のスプレッドシートの区画を直せません");
      // スプレッドシートをまたいで区画を移る更新は、書く前に Error（何も書かない）
      let crossError = "";
      try {
        open().update("2025-12a", { start: at(2026, 3, 3) }, { user: "verify" });
      } catch (e) {
        crossError = e.message;
      }
      verifyAssert_(/違うスプレッドシートにまたがって書けません/.test(crossError), `区画を移る更新が Error になりません（${crossError || "書けた"}）`);
      const after = open().get("2025-12a");
      verifyAssert_(after._partition === "2025" && after.version === 1, `Error のあとの行が ${after._partition}・版 ${after.version}（2025・版 1 のまま のはず）`);
      return `またがる readRange ${read.stats.reads} 回・rowHint と partitionHint の update ${hinted.stats.reads} 回・またがって移る更新は Error`;
    }
    case "gridLimit": {
      const { ss, open } = verifySetup_("partition", ctx);
      verifySeed_(open);   // 2025 の区画は 5 行・2026 の区画は 9 行（見出しを含む）
      open().insertMany([1, 2, 3, 4, 5].map((d) => verifyEntry_(`2026-05-${d}`, at(2026, 5, d))), "verify");
      const small = ss.getSheetByName("records_2025");
      small.deleteRows(10, small.getMaxRows() - 9);   // 2025 の区画のシートを 9 行にする（行の少ない区画）
      const target = open().get("2026-05-5");
      verifyAssert_(target._row > 9 && target._partition === "2026", `対象の行が ${target._partition} の ${target._row} 行目（2026 の 10 行目より下のはず）`);
      const hinted = gssdbWithStats_(() => open().update(target.id, { name: "区画あり" },
        { expectedVersion: target.version, rowHint: target._row, partitionHint: target._partition, user: "verify" }));
      verifyAssert_(hinted.result.ok && hinted.stats.reads === 1, `partitionHint あり: ${hinted.stats.reads} 回（1 回のはず）`);
      const unhinted = gssdbWithStats_(() => open().update(target.id, { name: "区画なし" },
        { expectedVersion: target.version + 1, rowHint: target._row, user: "verify" }));
      verifyAssert_(unhinted.result.ok && unhinted.stats.reads === 4, `partitionHint なし: ${unhinted.stats.reads} 回（失敗した 1 回を含めて 4 回のはず）`);
      const p = verifySetup_("plain", ctx);
      p.open().insertMany([1, 2, 3].map((d) => verifyEntry_(`p${d}`, at(2026, 1, d))), "verify");
      const sheet = p.ss.getSheetByName("records");
      sheet.deleteRows(6, sheet.getMaxRows() - 5);
      const plainRes = gssdbWithStats_(() => p.open().update("p3", { name: "区画の無い表" }, { rowHint: 50, user: "verify" }));
      verifyAssert_(plainRes.result.ok && plainRes.stats.reads === 4, `区画の無い表: ${plainRes.stats.reads} 回（失敗した 1 回を含めて 4 回のはず）`);
      verifyAssert_(open().get(target.id).name === "区画なし" && p.open().get("p3").name === "区画の無い表", "書いた値が読めません");
      return "partitionHint あり 1 回・なし 4 回・区画の無い表 4 回";
    }
    case "sequence": {
      const { ss, def, open } = verifySetup_("plain", ctx, { id: { generate: "sequential" } });
      const entry = (/** @type {number} */ d) => verifyEntry_(undefined, at(2026, 1, d), { name: `${d} 日` });
      const lastId = () => gssdbSheetsGet_(ss.getId(), ["'_gssdb_sequences'!A2:B"])[0].find((r) => r[0] === "records")[1];
      const first = gssdbWithStats_(() => ids(open().insertMany([entry(1), entry(2)], "verify")));
      verifyAssert_(first.result === "1,2" && first.stats.reads === 1 && first.stats.writes === 2,
        `insertMany: ID ${first.result}・読み ${first.stats.reads}・書き ${first.stats.writes}（1,2・読み 1・書き 2 のはず）`);
      const t = open();
      t.readAll();
      const batch = gssdbWithStats_(() => gssdbWriteBatch_([{ table: t, inserts: [entry(3)] }], "verify"));
      verifyAssert_(batch.result.ok && batch.stats.writes === 1, `gssdbWriteBatch_: 書き ${batch.stats.writes}（1 のはず）`);
      verifyAssert_(lastId() === 3, `記録の番号が ${JSON.stringify(lastId())}（数値の 3 のはず）`);
      const read = open().readAll().map((r) => r.id);
      verifyAssert_(JSON.stringify(read) === "[1,2,3]", `読んだ ID が ${JSON.stringify(read)}（数値の [1,2,3] のはず）`);
      ss.getSheetByName("_gssdb_sequences").getRange(2, 2, 1, 1).setValues([[0]]);   // 人が番号を小さくした
      gssdbRebuildIndexes_(def, { spreadsheet: ss });
      const next = ids(open().insertMany([entry(4)], "verify"));
      verifyAssert_(next === "4", `索引の作り直しのあとの番号が ${next}（4 のはず）`);
      return "1〜4 が続けて付く";
    }
    case "findById": {
      const { open } = verifySetup_("both", ctx, { id: { generate: "sequential" } });
      for (const [y, m] of verifyMonths_()) {   // 月ごとに 3 行（ID は 1〜18）
        open().insertMany([1, 2, 3].map((d) => verifyEntry_(undefined, at(y, m, d), { name: `${m}-${d}` })), "verify");
      }
      open().readAll();   // 目録をキャッシュに入れる
      const got = gssdbWithStats_(() => open().get(8));   // 2026-01 の 2 行目
      verifyAssert_(!!got.result && got.result.name === "1-2" && got.stats.reads === 2,
        `get(8): ${got.result && got.result.name}・読み ${got.stats.reads}（1-2・読み 2 のはず）`);
      const upd = gssdbWithStats_(() => open().update(8, { name: "直した" }, { expectedVersion: 1, user: "verify" }));
      verifyAssert_(upd.result.ok && upd.stats.reads === 2 && upd.stats.writes === 1,
        `update: 読み ${upd.stats.reads}・書き ${upd.stats.writes}（読み 2・書き 1 のはず）`);
      open().update(2, { start: at(2026, 3, 9) }, { user: "verify" });   // 区画を移る
      const moved = open().get(2);
      verifyAssert_(!!moved && moved._partition === "2026", `区画を移った行が ${moved && moved._partition}（2026 のはず）`);
      const all = Array.from({ length: 18 }, (_, i) => i + 1).filter((id) => open().get(id)?.id !== id);
      verifyAssert_(all.length === 0, `見つからない ID: ${all.join(",")}`);
      return `get の行 ${got.stats.rowsRead} 行`;
    }
    case "readByRows": {
      const { ss, def, open } = verifySetup_("partition", ctx);
      // 40 行おきの行を 100 行（範囲を並べる長さの目安を超え、いくつかの範囲がまとまる数）と、続いた 5 行
      open().insertMany(Array.from({ length: 4000 }, (_, i) => verifyEntry_(`r${i}`, at(2026, 1, 1),
        { name: i % 40 === 0 ? "far" : i > 100 && i < 106 ? "near" : "x" })), "verify");
      open().readAll();   // 目録をキャッシュに入れる
      const t = open();
      const far = gssdbWithStats_(() => t.readBy("name", "far"));
      const expected = Array.from({ length: 100 }, (_, i) => `r${i * 40}`).join(",");
      verifyAssert_(ids(far.result) === expected, `離れた行が ${far.result.length} 行（100 行のはず）`);
      verifyAssert_(far.stats.reads === 3, `離れた行: 読み ${far.stats.reads} 回（3 回のはず）`);
      const near = gssdbWithStats_(() => t.readBy({ name: ["near", "none"], start: at(2026, 1, 1) }));
      verifyAssert_(ids(near.result) === "r101,r102,r103,r104,r105" && near.stats.reads === 2, `続いた行: ${ids(near.result)}・読み ${near.stats.reads} 回（2 回のはず）`);
      const none = gssdbWithStats_(() => t.readBy("name", "none"));
      verifyAssert_(none.result.length === 0 && none.stats.reads === 1, `合う行なし: ${none.result.length} 行・読み ${none.stats.reads} 回（1 回のはず）`);
      const p = gssdbOpen_({ ...def, tables: { A: def.tables.LOG, B: def.tables.LOG } }, ss);
      const both = gssdbWithStats_(() => {
        gssdbLoad_([{ table: p.A, by: { name: "near" } }, { table: p.B, by: { name: "far" } }]);
        return [p.A.readBy("name", "near").length, p.B.readBy("name", "far").length].join(",");
      });
      verifyAssert_(both.result === "5,100" && both.stats.reads === 3, `2 つの表: ${both.result}・読み ${both.stats.reads} 回（5,100・3 回のはず）`);
      return `離れた 100 行を読むのに返った行 ${far.stats.rowsRead} 行`;
    }
    case "vacuum": {
      const { ss, def, open } = verifySetup_("both", ctx);
      verifySeed_(open);
      const sheet = ss.getSheetByName("records_2026");
      const memo = sheet.getLastColumn() + 1;
      sheet.getRange(1, memo, 9, 1).setValues([["memo"], ...Array.from({ length: 8 }, (_, i) => [`メモ${i + 2}`])]);   // 人が足した列
      SpreadsheetApp.flush();
      open().update("2025-11a", { start: at(2026, 3, 7) }, { user: "verify" });   // 区画を移る
      open().deleteById("2026-01b");
      open().deleteById("2026-02a");
      gssdbPrepareDb_(def, { spreadsheet: ss });
      const read = () => JSON.stringify([open().readAll(), open().readRange("start", { from: at(2026, 3, 1) }), [open().get("2025-11a")]]
        .map((records) => records.map(({ _row, ...rest }) => rest)));
      const old = open().get("2026-04b");
      const before = read();
      const forecast = gssdbVacuumTable_(def, "LOG", { dryRun: true, spreadsheet: ss });
      const done = gssdbVacuumTable_(def, "LOG", { spreadsheet: ss });
      const counts = [forecast, done].map((r) => r.partitions.map((p) => `${p.partition}: ${p.removed}/${p.remaining}`).join("、"));
      verifyAssert_(done.done && counts.every((x) => x === "2025: 1/3、2026: 2/7"), `試し実行と整理の結果が ${counts.join("／")}（2025: 1/3、2026: 2/7 のはず）`);
      verifyAssert_(read() === before, "整理の前後で、読んだ結果が違います");
      const ranged = gssdbWithStats_(() => open().readRange("start", { from: at(2026, 3, 1), to: at(2026, 3, 6) }));
      verifyAssert_(ids(ranged.result) === "2026-03a" && ranged.stats.reads === 2, `整理のあとの readRange: ${ids(ranged.result)}・読み ${ranged.stats.reads} 回（2 回のはず）`);
      const updated = open().update(old.id, { name: "前の行番号" }, { expectedVersion: old.version, rowHint: old._row, partitionHint: old._partition, user: "verify" });
      verifyAssert_(updated.ok && updated.record._row === old._row - 2, `前の rowHint の update が ${updated.record._row} 行目に書いた（${old._row - 2} 行目のはず）`);
      const [values] = gssdbSheetsGet_(ss.getId(), ["'records_2026'"]);
      const memos = values.slice(1).map((r) => `${r[verifyCol_(values[0], "id")]}=${r[memo - 1] ?? ""}`).join(",");
      verifyAssert_(memos === "2026-01a=メモ2,2026-02b=メモ5,2026-03a=メモ6,2026-03b=メモ7,2026-04a=メモ8,2026-04b=メモ9,2025-11a=", `人が足した列が ${memos}`);
      // 下に空の行が無いシートで、データの行がすべて削除の行のとき
      const p = verifySetup_("plain", ctx);
      p.open().insertMany([1, 2].map((d) => verifyEntry_(`p${d}`, at(2026, 1, d))), "verify");
      const small = p.ss.getSheetByName("records");
      small.deleteRows(4, small.getMaxRows() - 3);
      SpreadsheetApp.flush();
      p.open().deleteById("p1");
      p.open().deleteById("p2");
      gssdbVacuumTable_(p.def, "LOG", { spreadsheet: p.ss });
      p.open().insertMany([verifyEntry_("p3", at(2026, 1, 3))], "verify");
      verifyAssert_(ids(p.open().readAll()) === "p3", `全部を取り除いたあとに足した行が ${ids(p.open().readAll())}（p3 のはず）`);
      const [header] = gssdbSheetsGet_(p.ss.getId(), ["'records'!1:1"])[0];
      SpreadsheetApp.flush();
      const format = small.getRange(2, verifyCol_(header, "start") + 1, 1, 1).getNumberFormat();
      verifyAssert_(format === "yyyy/mm/dd hh:mm:ss", `足した行の開始の表示形式が ${format}`);
      return `${counts[1]}・表示形式 ${format}`;
    }
    case "prepareDb": {
      const ss = ctx.create("DB の準備");
      const base = benchDefOf_("both");
      /** @type {string[]} */
      const ran = [];
      const master = (/** @type {string} */ sheetName) => ({ sheetName, versioned: false, cached: false, columns: [{ key: "name", name: "name", type: "text" }] });
      const first = { ...base, tables: { ...base.tables, KIND: master("kinds") },
        baseline: { upgradeId: "u0", tables: { ...base.tables, KIND: master("old_kinds") }, defaults: { KIND: [{ name: "a" }, { name: "b" }] } },
        upgrades: () => [{ id: "u1", description: "初期値の名前とシート名を変える",
          run: (/** @type {any} */ _, /** @type {GssdbUpgradeContext} */ ctx) => {
            const [sheet] = ctx.sheetsOf("old_kinds");
            const at = sheet.getDataRange().getValues().findIndex((r) => r[0] === "b");   // Sheets API で書いた初期値を SpreadsheetApp で読む
            sheet.getRange(at + 1, 1).setValues([["c"]]);
            ran.push("u1");
            return ctx.renameTable("old_kinds", "kinds");
          } }] };
      let stopped = "";
      try {
        gssdbPrepareDb_({ ...first, currentUser: () => { throw new Error("止める"); } }, { spreadsheet: ss });   // 記録の行を書く前に止まる
      } catch (e) {
        stopped = e.message;
      }
      verifyAssert_(stopped === "止める", `途中で止まりません（${stopped || "終わった"}）`);
      gssdbPrepareDb_(first, { spreadsheet: ss });
      const recorded = () => gssdbSheetsGet_(ss.getId(), ["'_gssdb_upgrades'!A2:A"])[0].map((r) => r[0]).join(",");
      const names = ss.getSheets().map((s) => s.getName()).filter((name) => name.startsWith("_gssdb")).sort().join(",");
      verifyAssert_(ran.length === 1 && recorded() === "u0,u1", `変更処理を ${ran.length} 回実行し、記録が ${recorded()}（1 回・u0,u1 のはず）`);
      const kinds = gssdbOpen_(first, ss).KIND.readAll().map((r) => r.name).join(",");
      verifyAssert_(kinds === "a,c", `初期値が ${kinds}（a,c のはず）`);
      verifyAssert_(names === "_gssdb_catalog,_gssdb_index,_gssdb_upgrades", `隠しシートが ${names}`);
      verifyAssert_(ss.getSheetByName("_gssdb_upgrades").isSheetHidden(), "記録のシートが隠れていません");
      verifySeed_(() => gssdbOpen_(first, ss).LOG);
      const columns = base.tables.LOG.columns.map((col) => (col.key === "name" ? { ...col, name: "work_name" } : col));
      const second = { ...first, tables: { ...first.tables, LOG: { ...base.tables.LOG, columns: [...columns, { key: "place", name: "place", type: "text" }] } },
        upgrades: () => [...first.upgrades(), { id: "u2", description: "見出しを変える",
          run: (/** @type {any} */ _, /** @type {GssdbUpgradeContext} */ { sheetsOf }) => sheetsOf("LOG").map((sheet) => {
            const range = sheet.getRange(1, 1, 1, sheet.getLastColumn());
            range.setValues([range.getValues()[0].map((h) => (h === "name" ? "work_name" : h))]);
            return sheet.getName();
          }) }] };
      gssdbPrepareDb_(second, { spreadsheet: ss });
      verifyAssert_(ran.length === 1 && recorded() === "u0,u1,u2", `記録が ${recorded()}（u0,u1,u2 のはず）`);
      const open = () => gssdbOpen_(second, ss).LOG;
      const range = { from: at(2026, 3, 1), to: at(2026, 4, 10) };
      open().readRange("start", range);   // 目録と索引の案内をキャッシュに入れる
      const read = gssdbWithStats_(() => open().readRange("start", range).map((r) => `${r.name}${r.place ?? ""}`).join(","));
      verifyAssert_(read.result === "2026-03a,2026-03b,2026-04a" && read.stats.reads === 2, `読んだ作業名が ${read.result}・読み ${read.stats.reads} 回（2 回のはず）`);
      const dump = () => JSON.stringify(gssdbSheetsGet_(ss.getId(), ["'records_2025'", "'records_2026'", "'_gssdb_catalog'", "'_gssdb_upgrades'"]));
      const before = dump();
      gssdbPrepareDb_(second, { spreadsheet: ss });
      verifyAssert_(dump() === before, "続けて実行すると、表の中身が変わります");
      return "止まってもやり直せる・1 回で終わる・続けて実行しても同じ";
    }
    case "clock": {
      const steps = [];
      let last = Date.now();
      const limit = last + 2000;
      while (steps.length < 5 && Date.now() < limit) {
        const now = Date.now();
        if (now !== last) {
          steps.push(now - last);
          last = now;
        }
      }
      const step = steps.length ? Math.min(...steps) : NaN;
      verifyAssert_(step <= 16, `Date.now の刻みが ${step} ms`);
      return `Date.now の刻み ${step} ms`;
    }
    default:
      throw new Error(`確かめること「${key}」はありません。`);
  }
}

/**
 * 1 つの形で同じ操作を流し、結果（_row・_partition と更新日時を除く）と Sheets API の回数を返す（test/shapes.test.js と同じ流れを小さくしたもの）
 * @param {string} shape
 * @param {VerifyContext} ctx
 * @return {{ out: any[], calls: { readRange: number, update: number[] } }}
 */
function verifyScenario_(shape, ctx) {
  const { open } = verifySetup_(shape, ctx);
  const at = (/** @type {number} */ y, /** @type {number} */ m, /** @type {number} */ d, h = 9) => new Date(y, m - 1, d, h);
  const strip = (/** @type {GssdbRecord[]} */ records) => records.map(({ _row, _partition, updatedAt, ...rest }) => rest);
  const now = new Date(2026, 11, 22, 12);
  verifySeed_(open);
  // 回数（目録はキャッシュにある）
  const readRange = gssdbWithStats_(() => open().readRange("start", { from: at(2026, 4, 1) })).stats.reads;
  const target = open().get("2026-04a");
  const upd = gssdbWithStats_(() => open().update("2026-04a", { name: "回数" }, { expectedVersion: target.version, rowHint: target._row, partitionHint: target._partition, user: "verify" })).stats;
  const calls = { readRange, update: [upd.reads, upd.writes] };
  // 結果
  const out = [];
  const read = (/** @type {string} */ column, /** @type {any} */ range) => out.push(strip(open().readRange(column, range)));
  read("start", { from: at(2025, 12, 31), to: at(2026, 1, 6) });
  read("start", { from: at(2026, 3, 1) });
  read("start", { from: at(2024, 1, 1) });
  read("start", { to: at(2026, 1, 1) });
  read("name", { from: "2026-02", to: "2026-04" });
  out.push(strip(open().insertMany([verifyEntry_("n1", at(2026, 4, 21)), verifyEntry_("n2", at(2027, 3, 1))], "verify")));
  out.push(strip([open().update("2026-02a", { name: "直した" }, { user: "verify" }).record]));
  out.push(strip([open().update("2026-02b", { start: at(2026, 4, 9) }, { user: "verify" }).record]));     // 索引の列を変える
  out.push(strip([open().update("2025-11a", { start: at(2026, 3, 7) }, { user: "verify" }).record]));     // 区画のキーを変える
  out.push(strip(open().updateMany([{ id: "2026-01a", changes: { start: at(2027, 1, 30) } }, { id: "2026-01b", changes: { name: "x" } }], "verify")
    .map((r) => ("record" in r ? r.record : r))));
  out.push(strip([open().deleteById("2026-03a").record]));
  const t = open();
  t.readRange("start", { from: at(2026, 4, 1) });
  out.push(gssdbWriteBatch_([{ table: t, inserts: [verifyEntry_("n3", at(2026, 4, 30)), verifyEntry_("n4", at(2029, 1, 1))],
    updates: [{ id: "2026-04b", changes: { start: at(2025, 12, 1) } }] }], "verify", { now }).ok);
  const d = open();
  gssdbDeleteRecords_([{ table: d, records: d.readRange("start", { from: at(2026, 4, 25), to: at(2026, 5, 1) }) }]);
  for (const from of [at(2025, 1, 1), at(2025, 12, 1), at(2026, 3, 1), at(2027, 1, 1)]) read("start", { from });
  out.push(strip(open().readAll().sort((x, y) => (x.id < y.id ? -1 : 1))));
  out.push(open().readColumns(["id", "name"]).map((r) => r.id).sort());
  out.push(strip([open().get("2026-04b")]));
  return { out, calls };
}
