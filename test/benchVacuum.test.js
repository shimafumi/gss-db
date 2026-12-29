/**
 * 表の整理の計測の関数（bench/benchVacuum.js）: 件数を小さくして、モックの上で流す。
 * 速さは測れないので、前後で読んだ行の数が同じこと・取り除いた行の数・続きから進むこと・途中のスプレッドシートを捨てることを確かめる。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { createGasMocks, loadGas, plain } = require('../testing');
const { ROOT } = require('./helpers/boot');

const SMALL = { live: 6, moved: 60, archived: 40, repeat: 2, budgetMs: -3600 * 1000 };
const CASES = 4;

function bootVacuum() {
  const mocks = createGasMocks();
  const trashed = [];
  const DriveApp = { getFileById: (id) => ({ setTrashed: (v) => { if (v) trashed.push(id); } }) };
  const { context: c } = loadGas({ ...mocks.globals, DriveApp }, {
    root: ROOT, extraFiles: ['benchShapes.js', 'benchVacuum.js'].map((f) => path.join(ROOT, 'bench', f)),
  });
  return { ...mocks, c, trashed, state: () => JSON.parse(mocks.scriptProperties.GSSDB_BENCH_VACUUM_STATE || 'null') };
}

test('benchVacuumRun: 1 つずつ続きから測り、前後で読んだ行の数が同じ。読む行は減る。使ったスプレッドシートは捨てる', () => {
  const app = bootVacuum();
  let last;
  for (let i = 1; i <= CASES; i++) {
    last = plain(app.c.benchVacuumRun(SMALL)).at(-1);
    assert.equal(app.state().next, i);
  }
  assert.match(last, /^終わりました/);
  const [header, ...rows] = app.created.find((s) => s.id === app.state().resultId).getSheetByName('結果').dump();
  assert.equal(rows.length, CASES * 6);
  const of = (label, op, column) => rows.find((r) => r[2] === label && r[3] === op)[header.indexOf(column)];
  const returned = '返した行・取り除いた行';
  for (const [label, removed] of [['移った行が残る', 60], ['移った行が残る・索引', 60], ['1 行おきに削除の行', 100], ['1 行おきに削除の行・索引', 100]]) {
    assert.deepEqual([of(label, '試し実行', returned), of(label, '整理', returned)], [removed, removed], label);
    assert.deepEqual([of(label, '前: ふだん読む行を読む', returned), of(label, '後: ふだん読む行を読む', returned)], [6, 6], label);
    assert.deepEqual([of(label, '前: ふだん読む行を読む', '読んだ行'), of(label, '後: ふだん読む行を読む', '読んだ行')].map((n) => n - (label.endsWith('索引') ? 1 : 0)), [67, 7], label);
  }
  assert.equal(app.trashed.length, CASES);
  app.c.benchVacuumCleanup();
  assert.equal(app.state(), null);
});

test('benchVacuumRun: 途中で失敗した組み合わせは、そのスプレッドシートを捨てて始めからやり直す', () => {
  const app = bootVacuum();
  app.sheetsApi.fail = true;
  assert.throws(() => app.c.benchVacuumRun(SMALL));
  app.sheetsApi.fail = false;
  const { workId } = app.state();
  assert.ok(workId);
  app.c.benchVacuumRun(SMALL);
  assert.equal(app.trashed[0], workId);
  assert.equal(app.state().next, 1);
});
