/**
 * 本物の GAS での検証の関数（bench/verifyShapes.js）を、モックの上で流す。
 * モックでは全部が合うこと（本物で合わなければ、本物の動きがモックと違う）・続きから進むこと・合わないときに残すことを確かめる。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { createGasMocks, loadGas } = require('../testing');
const { ROOT } = require('./helpers/boot');

function bootVerify() {
  const mocks = createGasMocks();
  const trashed = [];
  const DriveApp = { getFileById: (id) => ({ setTrashed: (v) => { if (v) trashed.push(id); } }) };
  const gas = loadGas({ ...mocks.globals, DriveApp }, {
    root: ROOT, extraFiles: ['benchShapes.js', 'verifyShapes.js'].map((f) => path.join(ROOT, 'bench', f)),
  });
  const state = () => JSON.parse(mocks.scriptProperties.GSSDB_VERIFY_STATE || 'null');
  const resultSheet = (name) => mocks.created.find((s) => s.id === state().resultId).getSheetByName(name);
  return { ...mocks, gas, c: gas.context, trashed, state, resultSheet };
}

const CHECKS = 20;

/** 1 回の実行で 1 つずつ進める。0 だと、テストの間にパソコンの時計が戻ったとき、2 つ以上進んで回数が合わなくなる */
const ONE_BY_ONE = { budgetMs: -3600 * 1000 };

test('verifyRun: モックでは全部が合う。時間で止まっても続きから進み、合ったものは捨てる', () => {
  const app = bootVerify();
  let calls = 0;
  let last;
  do {
    last = app.c.verifyRun(ONE_BY_ONE);
    calls++;
  } while (app.state().run.next < CHECKS && calls < 50);
  assert.equal(calls, CHECKS, '1 回の実行で 1 つ（budgetMs が負）');
  assert.match(last.at(-1), /^終わりました（合わない・エラー 0 件）/);
  const [header, ...rows] = app.resultSheet('検証').dump();
  assert.deepEqual(header, ['回', '日時', '確かめること', '結果', '中身', '残したスプレッドシート']);
  assert.equal(rows.length, CHECKS);
  assert.deepEqual(rows.filter((r) => r[3] !== '合う').map((r) => `${r[2]}: ${r[4]}`), []);
  assert.equal(app.resultSheet('検証の出力').dump().length, 1 + 4, '形ごとの結果');
  const created = app.created.filter((s) => s.id !== app.state().resultId).map((s) => s.id);
  assert.deepEqual(app.trashed, created, '合ったものは全部捨てる');
  assert.deepEqual(app.state().kept, []);
});

test('verifyRun: 合わない・エラーのときは、作ったスプレッドシートを残し、verifyCleanup で捨てる。終わったあとは新しく確かめ直す', () => {
  const app = bootVerify();
  app.sheetsApi.fail = true;   // 1 つ目（範囲の batchGet）をエラーにする
  app.c.verifyRun(ONE_BY_ONE);
  app.sheetsApi.fail = false;
  const [, first] = app.resultSheet('検証').dump();
  assert.equal(first[3], 'エラー');
  assert.match(first[5], /^https:\/\/docs\.google\.com\/spreadsheets\/d\//);
  assert.equal(app.state().kept.length, 1);
  assert.equal(app.trashed.length, 0);
  while (app.state().run.next < CHECKS) app.c.verifyRun(ONE_BY_ONE);
  app.c.verifyRun(ONE_BY_ONE);
  assert.equal(app.state().run.name, '第 2 回');
  const kept = app.state().kept;
  const lines = app.c.verifyCleanup();
  assert.ok(kept.every((id) => app.trashed.includes(id)));
  assert.equal(lines[0], '残していたスプレッドシート 1 件をゴミ箱に入れました。');
  assert.equal(app.state(), null);
});
