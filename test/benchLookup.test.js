/**
 * 索引の計測の関数（bench/benchLookup.js）: 件数を小さくして、モックの上で流す。
 * 速さは測れないので、読み方によらず結果が同じこと・Sheets API の回数・続きから進むこと・まとめの形を確かめる。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { createGasMocks, loadGas, plain } = require('../testing');
const { ROOT } = require('./helpers/boot');

// budgetMs が 0 だと、テストの間にパソコンの時計が戻ったとき、1 回の実行で 2 つ以上進んで回数が合わなくなる
const SMALL = { sizes: [800, 1600], batchRows: 800, repeat: 1, budgetMs: -3600 * 1000 };

function bootLookup() {
  const mocks = createGasMocks();
  const trashed = [];
  const DriveApp = { getFileById: (id) => ({ setTrashed: (v) => { if (v) trashed.push(id); } }) };
  const { context: c } = loadGas({ ...mocks.globals, DriveApp }, {
    root: ROOT, extraFiles: ['benchShapes.js', 'benchScan.js', 'benchLookup.js'].map((f) => path.join(ROOT, 'bench', f)),
  });
  const state = () => JSON.parse(mocks.scriptProperties.GSSDB_BENCH_LOOKUP_STATE || 'null');
  const ss = (id) => mocks.created.find((s) => s.id === id);
  return { ...mocks, c, trashed, state, ss };
}

/** 終わるまで fn を呼ぶ（budgetMs が負なので、1 回の実行で 1 つずつ進む） */
function untilDone(fn, done) {
  for (let calls = 1; calls < 1000; calls++) {
    if (plain(fn()).at(-1).startsWith(done)) return calls;
  }
  throw new Error('終わりません');
}

test('読み方によらず同じ結果。索引は 2 回（案内がキャッシュに無ければ 3 回）で、読む行が表の行数によらない。書く操作の回数', () => {
  const app = bootLookup();
  untilDone(() => app.c.benchLookupPrepare(SMALL), '準備ができました');
  const state = { ...app.state(), written: 0 };
  const ready = (op, method, size) => {
    const form = method === 'indexCold' ? 'index' : method;
    return app.c.benchLookupReady_(state, { op, method, size, round: 1 }, app.ss(state.targets.find((t) => t.size === size && t.form === form).id));
  };
  const stats = (fn) => {
    const { result, stats: s } = app.c.gssdbWithStats_(fn);
    return { result, reads: s.reads, writes: s.writes, rowsRead: s.rowsRead };
  };
  for (const size of SMALL.sizes) {
    for (const op of ['readNew', 'readOld']) {
      const got = ['scan', 'index', 'indexCold', 'both', 'uuid'].map((method) => {
        const { tables } = ready(op, method, size);
        const id = app.c.benchLookupParentId_(method === 'uuid' ? 'uuid' : 'scan', app.c.benchLookupParent_(size, op));
        return stats(() => app.c.benchLookupReadBy_(tables, id));
      });
      const names = got.map((g) => plain(g.result.map((rows) => rows.map((r) => r.name))));
      assert.ok(names[0].every((rows) => rows.length > 0));
      names.forEach((n) => assert.deepEqual(n, names[0], `${size}・${op}`));
      assert.deepEqual(got.map((g) => g.reads), [2, 2, 3, 2, 2]);
      assert.ok(got[1].rowsRead <= 60, `読んだ行 ${got[1].rowsRead}`);
    }
    for (const op of ['weekNew', 'weekOld']) {
      const got = ['scan', 'index', 'indexCold', 'both'].map((method) => plain(ready(op, method, size).tables[0]
        .readRange('start', app.c.benchLookupWeek_(state, op)).map((r) => r.id)));
      assert.ok(got[0].length > 0);
      got.forEach((g) => assert.deepEqual(g, got[0], op));
    }
  }
  const measured = (op, method) => {
    const r = ready(op, method, 800);
    const { result, reads, writes } = stats(() => app.c.benchLookupDo_(state, { op, method, size: 800, round: 1 }, r));
    return [result, reads, writes];
  };
  assert.deepEqual(['scan', 'index', 'both'].map((m) => measured('move', m)), [[1, 1, 1], [1, 2, 1], [1, 2, 1]]);
  assert.deepEqual(['scan', 'index', 'uuid'].map((m) => measured('insertOne', m)), [[1, 1, 2], [1, 1, 2], [1, 1, 1]]);
  assert.equal(measured('insertMany', 'index')[0], 100);
});

test('benchLookupRun: 続きから測って結果とまとめを書く。準備の前は Error。片づけはデータだけを捨てる', () => {
  const app = bootLookup();
  assert.throws(() => app.c.benchLookupRun(), /先に benchLookupPrepare を/);
  untilDone(() => app.c.benchLookupPrepare({ ...SMALL, sizes: [800] }), '準備ができました');
  const steps = 5 + 5 + 4 + 4 + 5 + 3 + 3;
  assert.equal(untilDone(() => app.c.benchLookupRun(), '終わりました'), steps);
  const result = app.ss(app.state().resultId);
  const [resultHeader, ...results] = result.getSheetByName('結果').dump();
  assert.equal(results.length, steps);
  assert.equal(resultHeader.length, results[0].length);
  const [header, ...rows] = result.getSheetByName('まとめ').dump();
  assert.equal(rows.length, steps);
  assert.ok(rows.every((r) => typeof r[header.indexOf('返した行')] === 'number'), '読み方で行の数が違わない');
  const ids = app.state().targets.map((t) => t.id);
  assert.equal(ids.length, 4);
  app.c.benchLookupCleanup();
  assert.deepEqual(app.trashed, ids);
  assert.equal(app.state(), null);
});
