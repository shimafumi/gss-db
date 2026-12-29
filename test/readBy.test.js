/**
 * 値を指定して読む（table.readBy と、gssdbLoad_ の { table, column, value }）と、真偽値の列の区画。
 * 架空の定義 SAMPLE_FLAG_PARTITIONED_DB（3 つの表を真偽値の列で分ける。test/fixtures/sampleDb.js）を使う。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

const NOW = new Date(2026, 11, 25, 12);
const ids = (records) => plain(records.map((r) => r.id));
const at = (y, m, d) => new Date(y, m - 1, d, 9);

function fboot(name = 'SAMPLE_FLAG_PARTITIONED_DB') {
  const app = boot({ prepare: false });
  const def = app.gas.get(name);
  app.c.gssdbPrepareDb_(def);
  return { ...app, def, open: () => app.c.gssdbOpen_(def),
    ranges: () => plain(app.sheetsApi.calls.filter((x) => x.method === 'batchGet').map((x) => x.ranges)) };
}

/** 3 つの表に、active の行（1）と archived の行（2）を 1 行ずつ。目録はキャッシュに入れておく */
function seed(app) {
  const t = app.open();
  app.c.gssdbWriteBatch_([
    { table: t.TASK, inserts: [{ id: 't1', title: 'a' }, { id: 't2', title: 'b', archived: true }] },
    { table: t.WORK_LOG, inserts: [{ id: 'w1', name: 'a' }, { id: 'w2', name: 'b', excluded: true }] },
    { table: t.DAY_NOTE, inserts: [{ id: 'd1', kind: 'a' }, { id: 'd2', kind: 'b', archived: true }] },
  ], 'tester', { now: NOW });
  app.open().TASK.readAll();
  return app;
}

const activeOf = (t) => [
  { table: t.TASK, column: 'archived', value: false },
  { table: t.WORK_LOG, column: 'excluded', value: false },
  { table: t.DAY_NOTE, column: 'archived', value: false },
];

/** 3 つの表の、値が value の行の ID */
const idsBy = (t, value) => [t.TASK.readBy('archived', value), t.WORK_LOG.readBy('excluded', value), t.DAY_NOTE.readBy('archived', value)].map(ids);

test('gssdbLoad_ の { table, column, value }: いくつかの表のその値の区画と、ほかの表の全部を 1 回で読み、readBy は通信しない', () => {
  const app = seed(fboot());
  const t = app.open();
  assert.equal(app.count(() => app.c.gssdbLoad_([...activeOf(t), t.SUBTASK])).batchGets, 1);
  assert.deepEqual(app.ranges(), [["'tasks_active'", "'work_logs_active'", "'day_notes_active'", "'subtasks'"]], 'archived の区画は読まない');
  const after = app.count(() => idsBy(t, false));
  assert.deepEqual(after.result, [['t1'], ['w1'], ['d1']]);
  assert.equal(after.batchGets, 0);
  assert.equal(app.count(() => app.c.gssdbLoad_(activeOf(t))).batchGets, 0, '読んだ区画は読み直さない');
});

test('readBy: 先に読んでいなければ、その区画だけを読む。返すのはコピー。表の全部とその一部を一緒に渡しても、同じ区画は 1 回だけ読む', () => {
  const app = seed(fboot());
  const t = app.open();
  assert.equal(app.count(() => t.TASK.readBy('archived', true)).batchGets, 1);
  assert.deepEqual(app.ranges(), [["'tasks_archived'"]]);
  t.TASK.readBy('archived', true)[0].title = '書き換え';
  assert.equal(t.TASK.readBy('archived', true)[0].title, 'b');
  const f = app.open();
  app.count(() => app.c.gssdbLoad_([f.TASK, activeOf(f)[0]]));
  assert.deepEqual(app.ranges(), [["'tasks_active'", "'tasks_archived'"]]);
  assert.deepEqual(ids(f.TASK.readAll()), ['t1', 't2']);
});

test('一部の区画だけを読んだ表は「全部を読んだ」としない: readAll・get は残りの区画だけを読んで、全部から返す', () => {
  const app = seed(fboot());
  const t = app.open();
  t.TASK.readBy('archived', false);
  const all = app.count(() => t.TASK.readAll());
  assert.deepEqual(ids(all.result), ['t1', 't2']);
  assert.deepEqual(app.ranges(), [["'tasks_archived'"]], '読んだ区画は読み直さない');
  const f = app.open();
  f.TASK.readBy('archived', false);
  assert.equal(f.TASK.get('t2').title, 'b');
  assert.equal(f.TASK.get('none'), null);
});

test('区画がまだ無ければ空（区画を作らない）。空のセル・値の無い追加は false の区画', () => {
  const app = fboot();
  const t = app.open();
  app.c.gssdbLoad_(activeOf(t));
  assert.deepEqual(plain(t.TASK.readBy('archived', false)), []);
  assert.equal(app.sheet('_gssdb_catalog').dump().length, 1);
  assert.equal(app.sheet('tasks_active'), null);
  app.open().TASK.insertMany([{ id: 'x' }, { id: 'y', archived: null }, { id: 'z', archived: false }], 'tester');
  assert.deepEqual(plain(app.sheet('_gssdb_catalog').dump().slice(1).map((r) => r[1])), ['active']);
  const s = app.sheet('tasks_active');
  s.setCell(2, s.dump()[0].indexOf('archived') + 1, '');   // 人がセルを空にした
  assert.deepEqual(ids(app.open().TASK.readBy('archived', false)), ['x', 'y', 'z']);
  assert.deepEqual(plain(app.open().TASK.readBy('archived', true)), []);
  assert.equal(app.open().TASK.update('x', { title: '直した' }).record._partition, 'active', '空のセルの行は、更新しても移らない');
});

test('真偽値を変える更新で行が移り、同じ実行・次の実行の readBy に反映される。空（null）にする更新は false の区画へ移る', () => {
  const app = seed(fboot());
  const t = app.open();
  app.c.gssdbLoad_([t.TASK]);
  const [row] = t.TASK.readBy('archived', false);
  const archived = app.count(() => t.TASK.update('t1', { archived: true }, { expectedVersion: 1, rowHint: row._row, partitionHint: row._partition }));
  assert.deepEqual([archived.result.ok, archived.result.record._partition, archived.batchGets, archived.spreadsheetBatchUpdates], [true, 'archived', 1, 1]);
  for (const table of [t.TASK, app.open().TASK]) {
    assert.deepEqual(ids(table.readBy('archived', false)), []);
    assert.deepEqual(ids(table.readBy('archived', true)), ['t2', 't1']);
  }
  const back = app.open();
  back.TASK.updateMany([{ id: 't1', changes: { archived: false } }, { id: 't2', changes: { archived: null } }], 'tester');
  for (const table of [back.TASK, app.open().TASK]) {
    assert.deepEqual(ids(table.readBy('archived', false)), ['t1', 't2']);
    assert.deepEqual(ids(table.readBy('archived', true)), []);
  }
  assert.equal(app.open().TASK.get('t1').version, 3);
  assert.equal(app.open().TASK.readAll().length, 2, '同じ ID が 2 行にならない');
});

test('gssdbWriteBatch_: 3 つの表の行を 1 回の batchUpdate で一緒に移す。headersOf に同じ表を渡せば、読み込みは最初の 1 回だけ', () => {
  const app = seed(fboot());
  const t = app.open();
  const read = app.count(() => app.c.gssdbLoad_(activeOf(t), { headersOf: [t.TASK, t.WORK_LOG, t.DAY_NOTE] }));
  assert.equal(read.batchGets, 1);
  assert.deepEqual(app.ranges(), [["'tasks_active'", "'work_logs_active'", "'day_notes_active'",
    "'tasks_archived'!1:1", "'work_logs_archived'!1:1", "'day_notes_archived'!1:1"]]);
  const { result, batchGets, spreadsheetBatchUpdates } = app.count(() => app.c.gssdbWriteBatch_([
    { table: t.TASK, updates: [{ id: 't1', changes: { archived: true }, expectedVersion: 1 }] },
    { table: t.WORK_LOG, updates: [{ id: 'w1', changes: { excluded: true }, expectedVersion: 1 }] },
    { table: t.DAY_NOTE, updates: [{ id: 'd1', changes: { archived: true }, expectedVersion: 1 }] },
  ], 'tester', { now: NOW }));
  assert.deepEqual([result.ok, batchGets, spreadsheetBatchUpdates], [true, 0, 1]);
  const f = app.open();
  assert.deepEqual(idsBy(f, true), [['t2', 't1'], ['w2', 'w1'], ['d2', 'd1']]);
  assert.deepEqual(idsBy(f, false), [[], [], []]);
});

test('gssdbWriteBatch_: 1 つの表の版が違う・書き込みが失敗したら、どの表の行も移らない。読んでいない区画の行の更新は GssdbError', () => {
  const app = seed(fboot());
  const updates = (t, version) => [
    { table: t.TASK, updates: [{ id: 't1', changes: { archived: true }, expectedVersion: 1 }] },
    { table: t.DAY_NOTE, updates: [{ id: 'd1', changes: { archived: true }, expectedVersion: version }] },
  ];
  const dump = () => ['tasks_active', 'tasks_archived', 'day_notes_active', 'day_notes_archived'].map((n) => plain(app.sheet(n).dump()));
  const before = dump();
  const t = app.open();
  app.c.gssdbLoad_(activeOf(t));
  const conflict = app.count(() => app.c.gssdbWriteBatch_(updates(t, 9), 'tester'));
  assert.deepEqual([conflict.result.conflict, conflict.spreadsheetBatchUpdates], [true, 0]);
  const f = app.open();
  app.c.gssdbLoad_(activeOf(f), { headersOf: [f.TASK, f.DAY_NOTE] });
  app.sheetsApi.fail = true;
  assert.throws(() => app.c.gssdbWriteBatch_(updates(f, 1), 'tester'));
  app.sheetsApi.fail = false;
  assert.deepEqual(dump(), before);
  const g = app.open();
  g.TASK.readBy('archived', false);
  assert.throws(() => app.c.gssdbWriteBatch_([{ table: g.TASK, updates: [{ id: 't2', changes: { archived: false } }] }], 'tester'),
    (e) => e.name === 'GssdbError' && /読んだ範囲にありません.*readBy/.test(e.message));
});

test('preload の行の指定と一緒に使う: 親の行だけを読み、親の表のほかの行は読まない。一部の区画だけを読んだ表は、そのあとも「全部を読んだ」としない', () => {
  const app = seed(fboot());
  const t = app.open();
  app.c.gssdbLoad_(activeOf(t));
  let parent;
  const saved = app.count(() => t.WORK_LOG.update('w1', { name: 'c' }, { expectedVersion: 1, rowHint: 2, partitionHint: 'active',
    preload: [{ table: t.TASK, id: 't2', rowHint: 2, partitionHint: 'archived' }], guard: () => { parent = t.TASK.get('t2'); } }));
  assert.deepEqual([saved.result.ok, saved.batchGets, parent.title, parent._partition], [true, 1, 'b', 'archived']);
  assert.ok(app.ranges()[0].every((range) => range.includes('!')), 'シート全体の範囲は読まない');
  assert.deepEqual(ids(t.TASK.readBy('archived', false)), ['t1']);
  assert.deepEqual(ids(t.TASK.readBy('archived', true)), ['t2']);
  assert.deepEqual(ids(t.TASK.readAll()), ['t1', 't2']);
});

test('preload の行の指定で読んだ行は、その行が区画を移ったら捨てる（移ったあとの get は新しい区画の行）', () => {
  const app = seed(fboot());
  const t = app.open();
  const spec = { table: t.TASK, id: 't1', rowHint: 2, partitionHint: 'active' };
  t.WORK_LOG.update('w1', { name: 'c' }, { preload: [spec], guard: () => assert.equal(t.TASK.get('t1').archived, false) });
  t.TASK.update('t1', { archived: true }, { rowHint: 2, partitionHint: 'active' });
  // 前の区画を指す古い手がかりのままでも、移った先の行を見つける
  t.WORK_LOG.update('w1', { name: 'd' }, { preload: [spec], guard: () => assert.equal(t.TASK.get('t1')._partition, 'archived') });
  assert.equal(t.TASK.get('t1').archived, true);
});

test('gssdbDeleteRecords_・deleteById: 真偽値の区画の行を消せる', () => {
  const app = seed(fboot());
  const t = app.open();
  app.c.gssdbDeleteRecords_([{ table: t.TASK, records: t.TASK.readBy('archived', true) }], 'tester');
  assert.deepEqual(ids(t.TASK.readBy('archived', true)), []);
  assert.equal(app.open().TASK.deleteById('t1').ok, true);
  assert.deepEqual(ids(app.open().TASK.readAll()), []);
});

test('日時の列の区画: その値の区画だけを読み、値が同じ行だけを返す。区画の列でない列・区画の無い表でも、同じ書き方で同じ結果になる', () => {
  const app = fboot('SAMPLE_PARTITIONED_DB');
  app.open().WORK_LOG.insertMany([{ id: 'a', name: 'x', start: at(2025, 5, 1) }, { id: 'b', name: 'x', start: at(2026, 5, 1) },
    { id: 'c', name: 'y', start: at(2026, 6, 1) }], 'tester');
  app.open().TASK.insertMany([{ id: 't1', title: 'a' }, { id: 't2', title: 'b', archived: true }], 'tester');
  app.open().WORK_LOG.readAll();
  const t = app.open();
  assert.deepEqual(ids(app.count(() => t.WORK_LOG.readBy('start', at(2026, 5, 1))).result), ['b']);
  assert.deepEqual(app.ranges(), [["'work_logs_2026'"]]);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('name', 'x')), ['a', 'b']);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('excluded', false)), ['a', 'b', 'c']);
  // 区画の無い表: 使う側のコードは同じ（boolean の列が false だけの条件は、全体を 1 回で読む）
  const f = app.open();
  app.count(() => app.c.gssdbLoad_([{ table: f.TASK, column: 'archived', value: false }]));
  assert.deepEqual(app.ranges(), [["'tasks'"]]);
  assert.deepEqual(ids(f.TASK.readBy('archived', false)), ['t1']);
  assert.deepEqual(ids(f.TASK.readBy('archived', true)), ['t2']);
});

test('索引で一部だけを読んだ表の readBy は、読んでいない範囲の行も返す', () => {
  const app = fboot('SAMPLE_INDEXED_DB');
  for (const m of [1, 2, 3]) {
    app.open().WORK_LOG.insertMany([1, 2].map((d) => ({ id: `m${m}${d}`, name: `n${d}`, start: at(2026, m, d) })), 'tester');
  }
  const t = app.open();
  t.WORK_LOG.readRange('start', { from: at(2026, 3, 1) });
  assert.deepEqual(ids(t.WORK_LOG.readBy('name', 'n1')), ['m11', 'm21', 'm31']);
});

test('readBy・gssdbLoad_: 無い列・空の値・真偽値の列に真偽値でない値・種類の違う値は Error。真偽値の列の readRange・索引は Error のまま', () => {
  const app = seed(fboot());
  const t = app.open();
  const flat = app.gas.get('SAMPLE_DB');
  app.c.gssdbPrepareDb_(flat);
  for (const table of [t.TASK, app.c.gssdbOpen_(flat).TASK]) {
    assert.throws(() => table.readBy('nothing', 1), /項目「nothing」は表「tasks」にありません/);
    for (const value of [undefined, null, '']) assert.throws(() => table.readBy('archived', value), /項目「archived」の値が空です/);
    assert.throws(() => table.readBy('archived', 'false'), /true か false を渡してください（string でした）/);
    assert.throws(() => app.c.gssdbLoad_([{ table, column: 'archived', value: 0 }]), /true か false を渡してください（number でした）/);
    assert.throws(() => table.readRange('archived', { from: false }), /範囲で読めません/);
  }
  assert.throws(() => t.TASK.readBy('title', 5), /値を比べられません/);
  assert.throws(() => app.c.gssdbOpen_({ ...flat, tables: { X: { ...flat.tables.TASK, indexes: [{ column: 'archived' }] } } }), /索引に使えません/);
});

// 不具合: 足す行の区画を onInsert を呼ぶ前の値で決めるので、onInsert が区画の列を変えると、変える前の値の区画に入り、
// readBy・readRange で見つからない（insertMany・gssdbWriteBatch_ の追加・replaceAll。区画の列の型によらない）
test('onInsert が区画の列を変えたら、変えたあとの値の区画に入る（今は失敗する）', () => {
  const app = fboot();
  const def = { ...app.def, tables: { TASK: { ...app.def.tables.TASK, onInsert: () => ({ archived: true }) } } };
  app.c.gssdbOpen_(def).TASK.insertMany([{ id: 'x' }], 'tester');
  assert.throws(() => assert.deepEqual(ids(app.c.gssdbOpen_(def).TASK.readBy('archived', true)), ['x']));
});
