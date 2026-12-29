/**
 * 読み方の計測の関数（bench/benchScan.js）: 件数を小さくして、モックの上で流す。
 * 速さは測れないので、3 つの読み方の結果が同じこと・Sheets API の回数と読む範囲・続きから進むこと・まとめの形を確かめる。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { createGasMocks, loadGas, plain } = require('../testing');
const { ROOT } = require('./helpers/boot');

// budgetMs が 0 だと、テストの間にパソコンの時計が戻ったとき、1 回の実行で 2 つ以上進んで回数が合わなくなる
const SMALL = { sizes: [800, 1600], batchRows: 500, repeat: 2, budgetMs: -3600 * 1000 };
const FORMS = ['single', 'partition'];
const METHODS = ['full', 'index', 'scan'];
const QUERIES = ['weekRecent', 'weekOld', 'parentRecent', 'parentOld', 'scattered'];

function bootScan() {
  const mocks = createGasMocks();
  const trashed = [];
  const DriveApp = { getFileById: (id) => ({ setTrashed: (v) => { if (v) trashed.push(id); } }) };
  const { context: c } = loadGas({ ...mocks.globals, DriveApp }, {
    root: ROOT, extraFiles: ['benchShapes.js', 'benchScan.js'].map((f) => path.join(ROOT, 'bench', f)),
  });
  const state = () => JSON.parse(mocks.scriptProperties.GSSDB_BENCH_SCAN_STATE || 'null');
  const ss = (id) => mocks.created.find((s) => s.id === id);
  return { ...mocks, c, trashed, state, ss };
}

/** 終わるまで fn を呼ぶ（budgetMs が負なので、1 回の実行で 1 つずつ進む） */
function untilDone(fn, done) {
  let calls = 0;
  while (calls < 1000) {
    calls++;
    if (plain(fn()).at(-1).startsWith(done)) return calls;
  }
  throw new Error('終わりません');
}

test('3 つの読み方の結果が、行数・形・探し方によらず同じ。回数は 1・2・3', () => {
  const app = bootScan();
  untilDone(() => app.c.benchScanPrepare(SMALL), '準備ができました');
  const state = app.state();
  assert.equal(state.targets.length, 4);
  for (const target of state.targets) {
    const ss = app.ss(target.id);
    app.c.benchScanWarm_(ss, target.form);
    for (const query of QUERIES) {
      const condition = app.c.benchScanCondition_(state, target.size, query);
      const got = METHODS.map((method) => app.c.gssdbWithStats_(() => app.c.benchScanRead_(ss, target.form, method, condition)));
      const name = `${target.key}・${query}`;
      const rows = got.map((g) => plain(g.result));
      assert.ok(rows[0].length > 0, name);
      METHODS.forEach((method, i) => assert.deepEqual(rows[i], rows[0], `${name}・${method}`));
      assert.deepEqual(got.map((g) => g.stats.reads), [1, 2, 3], name);
    }
  }
});

test('行の並び: 古い親には離れた行に後から足した子があり、散らばった値は全体に広がる', () => {
  const app = bootScan();
  untilDone(() => app.c.benchScanPrepare(SMALL), '準備ができました');
  const state = app.state();
  const target = state.targets.find((t) => t.size === 1600 && t.form === 'single');
  const spread = (query) => {
    const rows = plain(app.c.benchScanRead_(app.ss(target.id), 'single', 'full', app.c.benchScanCondition_(state, 1600, query))).map((r) => r._row);
    return Math.max(...rows) - Math.min(...rows);
  };
  assert.ok(spread('parentRecent') < 8);
  assert.ok(spread('parentOld') > 300);
  assert.ok(spread('scattered') > 1200);
});

test('benchScanRun: 続きから測って結果とまとめを書く。準備の前は Error。片づけはデータだけを捨てる', () => {
  const app = bootScan();
  assert.throws(() => app.c.benchScanRun(), /先に benchScanPrepare を/);
  untilDone(() => app.c.benchScanPrepare(SMALL), '準備ができました');
  const total = 4 * QUERIES.length * METHODS.length * 2;
  assert.equal(untilDone(() => app.c.benchScanRun(), '終わりました'), total);
  const result = app.ss(app.state().resultId);
  assert.equal(result.getSheetByName('結果').dump().length, 1 + total);
  const [header, ...rows] = result.getSheetByName('まとめ').dump();
  assert.equal(rows.length, 4 * QUERIES.length);
  assert.ok(rows.every((r) => typeof r[header.indexOf('返した行')] === 'number'), '読み方で行の数が違わない');
  const ids = app.state().targets.map((t) => t.id);
  assert.equal(ids.length, SMALL.sizes.length * FORMS.length);
  app.c.benchScanCleanup();
  assert.deepEqual(app.trashed, ids);
  assert.equal(app.state(), null);
});
