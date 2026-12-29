/**
 * 範囲で読む（table.readRange）: 範囲の絞り方・並び・読み込みの回数。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

/** 作業記録を 5 件（開始の順はシートの行の順と違う。1 件は開始が空、1 件は削除） */
function setup() {
  const app = boot();
  const { c, t } = app;
  const entry = (id, day, hour = 9) => ({ id, recorder: 'tester', name: id, start: day === null ? null : new Date(2026, 11, day, hour), end: null });
  c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry('e3', 3), entry('e1', 1), entry('e2b', 2, 10), entry('none', null), entry('e2a', 2, 10), entry('gone', 2)] }], 'tester');
  app.fresh().WORK_LOG.deleteById('gone');
  return app;
}

const ids = (records) => plain(records.map((r) => r.id));
const day = (d) => new Date(2026, 11, d);

test('readRange: from 以上・to 未満の行を、列の値の順（同じ値はシートの行の順）で返す。値が空の行と削除の行は入らない', () => {
  const { fresh } = setup();
  const t = fresh();
  assert.deepEqual(ids(t.WORK_LOG.readRange('start', { from: day(2), to: day(3) })), ['e2b', 'e2a']);
  assert.deepEqual(ids(t.WORK_LOG.readRange('start', { from: day(1), to: new Date(2026, 11, 3, 9) })), ['e1', 'e2b', 'e2a'], 'to と同じ値は入らない');
  assert.deepEqual(ids(t.WORK_LOG.readRange('start', { from: new Date(2026, 11, 2, 10) })), ['e2b', 'e2a', 'e3'], 'from と同じ値は入る。to を省く');
  assert.deepEqual(ids(t.WORK_LOG.readRange('start', { to: day(2) })), ['e1'], 'from を省く');
  assert.deepEqual(ids(t.WORK_LOG.readRange('start')), ['e1', 'e2b', 'e2a', 'e3'], 'どちらも省くと、値のある全部の行');
  assert.deepEqual(ids(t.WORK_LOG.readRange('start', { from: day(4) })), []);
});

test('readRange: 数値の列・文字の列でも読める（使う側の型は like の型で決める）', () => {
  const { t, fresh } = boot();
  t.SUBTASK.insertMany([
    { id: 'a', taskId: 't2', name: 'a', progress: 0.5, sortOrder: 'b' },
    { id: 'b', taskId: 't1', name: 'b', progress: 0, sortOrder: 'a' },
    { id: 'c', taskId: 't3', name: 'c', progress: 1, sortOrder: 'c' },
  ]);
  const f = fresh();
  assert.deepEqual(ids(f.SUBTASK.readRange('progress', { from: 0, to: 1 })), ['b', 'a']);
  assert.deepEqual(ids(f.SUBTASK.readRange('taskId', { from: 't2' })), ['a', 'c']);
  assert.deepEqual(ids(f.SUBTASK.readRange('sortOrder', { to: 'c' })), ['b', 'a'], '使う側の型 rank（fromCell で文字にする）');
});

test('readRange: 全体を 1 回で読み（preload の表も同じリクエスト）、この実行の中では読み直さない。返すのはコピー', () => {
  const { fresh, count, sheetsApi } = setup();
  const t = fresh();
  const first = count(() => t.WORK_LOG.readRange('start', { from: day(2), preload: [t.DAY_NOTE, t.PERSON] }));
  assert.equal(first.batchGets, 1);
  assert.deepEqual(plain(sheetsApi.calls[0].ranges), ["'work_logs'", "'day_notes'", "'people'"]);
  const again = count(() => [t.WORK_LOG.readRange('start', { to: day(2) }), t.WORK_LOG.readAll(), t.DAY_NOTE.readAll()]);
  assert.equal(again.batchGets, 0, '読んだ内容を使い回す');
  assert.equal(count(() => t.WORK_LOG.readRange('start', { preload: [t.TASK] })).batchGets, 1, 'まだ読んでいない preload の表だけを読む');
  t.WORK_LOG.readRange('start')[0].name = '書き換え';
  assert.notEqual(t.WORK_LOG.get('e1').name, '書き換え');
});

test('readRange: 範囲で読めない列・無い列・種類の違う値は Error', () => {
  const { fresh } = setup();
  const t = fresh();
  assert.throws(() => t.WORK_LOG.readRange('excluded', { from: false }), /項目「excluded」（型 boolean）は範囲で読めません/);
  assert.throws(() => t.WORK_LOG.readRange('nothing'), /項目「nothing」は表「work_logs」にありません/);
  assert.throws(() => t.WORK_LOG.readRange('start', { from: '2026-12-02' }), /値を比べられません（日時 と string）/);
});

test('readRange のあとの gssdbWriteBatch_ は、読んだ内容で版を比べる（読み直さない）', () => {
  const { c, fresh, count } = setup();
  const t = fresh();
  const [e1] = t.WORK_LOG.readRange('start', { to: day(2) });
  const { result, batchGets, spreadsheetBatchUpdates } = count(() => c.gssdbWriteBatch_([
    { table: t.WORK_LOG, updates: [{ id: e1.id, changes: { name: '直した' }, expectedVersion: e1.version }] }], 'tester'));
  assert.equal(result.ok, true);
  assert.deepEqual([batchGets, spreadsheetBatchUpdates], [0, 1]);
  assert.equal(fresh().WORK_LOG.get('e1').name, '直した');
});
