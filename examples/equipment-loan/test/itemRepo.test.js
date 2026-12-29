/**
 * サンプル（備品の貸し出し）のテスト。画面から呼ぶ関数（api.js）を、モックの上で呼んで確かめる。
 */
const path = require('node:path');
const { test } = require('node:test');
const assert = require('node:assert/strict');
// 使う側のプロジェクトでは require('gss-db/testing')
const { createGasMocks, loadGas, sourceFilesInPushOrder, countCalls, plain } = require('../../../testing');

const GSS_DB_ROOT = path.resolve(__dirname, '../../..');
const EXAMPLE_ROOT = path.resolve(__dirname, '..');

function boot() {
  const mocks = createGasMocks();
  const errors = [];
  const globals = { ...mocks.globals, console: Object.assign(Object.create(console), { error: (...args) => errors.push(args) }) };
  // 使う側のプロジェクトでは loadGas(globals, { root }) だけでよい（src/gssdb/ に写してあるので）。
  // このサンプルは src/gssdb/ を持たないので、gss-db の src/ を読み込んでから、サンプルの src/ を clasp と同じ順で足す
  const extraFiles = sourceFilesInPushOrder({ root: EXAMPLE_ROOT }).map((f) => path.join(EXAMPLE_ROOT, 'src', f));
  const gas = loadGas(globals, { root: GSS_DB_ROOT, extraFiles });
  const c = gas.context;
  c.prepareDb();
  return {
    ...mocks, gas, c, errors,
    db: () => c.gssdbOpen_(gas.get('LOAN_APP_DB')),
    count: (fn) => countCalls(mocks, fn),
  };
}

/** 今日から days 日後の "yyyy-MM-dd" */
function dateText(days) {
  const d = new Date();
  d.setDate(d.getDate() + days);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

test('loadScreen: 画面には DTO を返す（日付は文字列。次の保存に使う版と行番号を持つ）', () => {
  const { c } = boot();
  c.addItem({ name: 'カメラ', category: '撮影機材' });
  c.addItem({ name: 'ノートPC B', category: 'PC' });
  c.addItem({ name: 'ノートPC A', category: 'PC', note: '充電器つき' });
  const res = plain(c.loadScreen());
  assert.equal(res.ok, true);
  assert.deepEqual(res.categories, ['PC', '周辺機器', '撮影機材']);
  assert.deepEqual(res.items.map((i) => i.name), ['ノートPC A', 'ノートPC B', 'カメラ'], '区分の並び順 → 備品名');
  const { id, ...rest } = res.items[0];
  assert.ok(id);
  assert.deepEqual(rest, {
    version: 1, row: 4, partition: null, name: 'ノートPC A', category: 'PC', holder: null, dueDate: null, overdue: false, note: '充電器つき',
  });
});

test('loadScreen: 区分（マスタ）はキャッシュから読む。2 回目からは、備品だけを 1 回で読む', () => {
  const { c, count, sheetsApi } = boot();
  c.loadScreen();
  const { batchGets } = count(() => c.loadScreen());
  assert.equal(batchGets, 1);
  assert.deepEqual(plain(sheetsApi.calls[0].ranges.map((r) => r.split('!')[0])), ["'items'"]);
});

test('saveItem: 版と行番号を返せば、読み込み 1 回・書き込み 1 回。版が違えば書かずに、最新の内容を返す', () => {
  const { c, count } = boot();
  const added = c.addItem({ name: 'マウス', category: '周辺機器' }).item;
  const { result, batchGets, updates } = count(() => c.saveItem({ ...added, name: 'マウス（無線）', note: '電池式' }));
  assert.deepEqual([batchGets, updates], [1, 1]);
  assert.equal(result.ok, true);
  assert.deepEqual([result.item.name, result.item.note, result.item.version], ['マウス（無線）', '電池式', 2]);

  const stale = plain(c.saveItem({ ...added, name: '古い画面からの保存' }));
  assert.equal(stale.ok, false);
  assert.equal(stale.conflict, true);
  assert.deepEqual([stale.item.name, stale.item.version], ['マウス（無線）', 2], '最新の内容');
  assert.match(stale.message, /ほかの人が先に変えました/);
});

test('lendItem・returnItem: 備品と貸し出し記録を、まとめて 1 回で書く', () => {
  const { c, count, db } = boot();
  const added = c.addItem({ name: 'プロジェクター', category: '周辺機器' }).item;
  const due = dateText(7);

  const lent = count(() => c.lendItem({ id: added.id, version: added.version, borrower: '利用者A', dueDate: due }));
  assert.deepEqual([lent.batchGets, lent.spreadsheetBatchUpdates], [1, 1], '読み込み 1 回・書き込み 1 回');
  assert.equal(lent.result.ok, true);
  assert.deepEqual(plain([lent.result.item.holder, lent.result.item.dueDate, lent.result.item.version]), ['利用者A', due, 2]);
  const [loan] = db().LOAN.readAll();
  assert.deepEqual([loan.itemId, loan.borrower, loan.returnedAt], [added.id, '利用者A', null]);

  const again = c.lendItem({ id: added.id, version: 2, borrower: '利用者B', dueDate: due });
  assert.deepEqual(plain(again), { ok: false, message: '「プロジェクター」は貸し出し中です（利用者A）。' });

  const returned = c.returnItem({ id: added.id, version: 2 });
  assert.equal(returned.ok, true);
  assert.deepEqual([returned.item.holder, returned.item.dueDate, returned.item.version], [null, null, 3]);
  assert.ok(db().LOAN.readAll()[0].returnedAt instanceof Date);

  assert.deepEqual(plain(c.returnItem({ id: added.id, version: 3 })), { ok: false, message: '「プロジェクター」は貸し出していません。' });
});

test('lendItem: 古い版で貸し出そうとしたら、書かずに最新の内容を返す', () => {
  const { c, db } = boot();
  const added = c.addItem({ name: '三脚', category: '撮影機材' }).item;
  c.saveItem({ ...added, name: '三脚（大）' });
  const res = plain(c.lendItem({ id: added.id, version: 1, borrower: '利用者A', dueDate: dateText(1) }));
  assert.deepEqual([res.ok, res.conflict, res.item.name], [false, true, '三脚（大）']);
  assert.equal(db().LOAN.readAll().length, 0);
});

test('lendItem: 入力の誤りは、利用者へのメッセージにする', () => {
  const { c } = boot();
  const { id, version } = c.addItem({ name: 'ケーブル', category: '周辺機器' }).item;
  const lend = (input) => plain(c.lendItem({ id, version, borrower: '利用者A', dueDate: dateText(1), ...input })).message;
  assert.equal(lend({ dueDate: '2026/04/01' }), '日付「2026/04/01」が読めません（例: 2026-04-01）。');
  assert.equal(lend({ dueDate: '2026-02-30' }), '日付「2026-02-30」が読めません（例: 2026-04-01）。');
  assert.equal(lend({ dueDate: dateText(-1) }), '返却予定日が過ぎています。');
  assert.equal(lend({ borrower: ' ' }), '借りる人を入れてください。');
  assert.equal(lend({ id: 'no-such-id' }), '備品が見つかりません（削除されたかもしれません）。再読み込みしてください。');
});

test('overdue: 返却予定日を過ぎた、貸し出し中の備品', () => {
  const { c, db } = boot();
  const { id, version } = c.addItem({ name: 'タブレット', category: 'PC' }).item;
  c.lendItem({ id, version, borrower: '利用者A', dueDate: dateText(0) });
  assert.equal(c.loadScreen().items[0].overdue, false, '当日はまだ過ぎていない');
  db().ITEM.update(id, { dueDate: new Date(2000, 0, 1) });   // 日がたったことにする
  assert.equal(c.loadScreen().items[0].overdue, true);
});

test('addItem: 区分を確かめる。管理者がシートに足した直後の区分（キャッシュが古い）は、シートから読み直して受け付ける', () => {
  const { c, active } = boot();
  c.loadScreen();   // 区分がキャッシュに入る
  const sheet = active.getSheetByName('categories');
  sheet.setRows([['工具', true, 4]], sheet.getLastRow() + 1);
  assert.equal(c.addItem({ name: 'ドライバー', category: '工具' }).ok, true);
  assert.deepEqual(plain(c.addItem({ name: '何か', category: '無い区分' })), { ok: false, message: '区分「無い区分」はありません。' });
  assert.deepEqual(plain(c.addItem({ name: ' ', category: 'PC' })), { ok: false, message: '備品名を入れてください。' });
});

test('予期しない例外は、ログに残して一般的なメッセージにする（中身は画面に出さない）', () => {
  const { c, sheetsApi, errors } = boot();
  sheetsApi.fail = true;
  const res = plain(c.loadScreen());
  assert.equal(res.ok, false);
  assert.match(res.message, /管理者に連絡してください/);
  assert.doesNotMatch(res.message, /sheets/);
  assert.equal(errors.length, 1);
});
