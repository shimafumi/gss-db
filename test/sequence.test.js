/**
 * ID の付け方（id.js・sequence.js）: 連番の採番・ロック・書く順・番号の記録・DB の準備・表の名前の変更、uuid・none。
 * 架空の定義（test/fixtures/sampleDb.js）の作業記録・タスクの ID の付け方を変えて使う。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');
const { FakeSpreadsheet } = require('../testing');

const SHAPES = ['SAMPLE_DB', 'SAMPLE_PARTITIONED_DB', 'SAMPLE_INDEXED_DB', 'SAMPLE_PARTITIONED_INDEXED_DB'];
const SEQUENTIAL = { id: { generate: 'sequential' } };

/** 作業記録とタスクの ID の付け方を system にした定義で、DB の準備をする */
function qboot(shape = 'SAMPLE_DB', { system = SEQUENTIAL, ...options } = {}) {
  const app = boot({ prepare: false, ...options });
  const base = app.gas.get(shape);
  const def = { ...base, tables: { ...base.tables, WORK_LOG: { ...base.tables.WORK_LOG, system }, TASK: { ...base.tables.TASK, system } } };
  const setupResults = plain(app.c.gssdbPrepareDb_(def));
  return { ...app, def, setupResults, open: () => app.c.gssdbOpen_(def) };
}

const at = (y, m, d) => new Date(y, m - 1, d, 9);
const log = (start, extra = {}) => ({ recorder: 'tester', name: 'x', start, end: null, ...extra });
const ids = (records) => plain(records.map((r) => r.id));
const sequenceRows = (app) => plain(app.sheet('_gssdb_sequences').dump());
const lastId = (app, table) => sequenceRows(app).find((r) => r[0] === table)[1];

test('連番: 4 つの形とも、1 からの番号を付け、別に開いた表でも続きになる。記録は表ごとに 1 行（区画の表も全部の区画で 1 つ）', () => {
  for (const shape of SHAPES) {
    const app = qboot(shape);
    assert.deepEqual(sequenceRows(app), [['table', 'last_id'], ['tasks', 0], ['work_logs', 0]], shape);
    assert.ok(app.sheet('_gssdb_sequences').hidden);
    const [a, b] = [app.open(), app.open()];
    assert.deepEqual(ids(a.WORK_LOG.insertMany([log(at(2025, 12, 1)), log(at(2026, 1, 1))])), [1, 2], shape);
    assert.deepEqual(ids(b.WORK_LOG.insertMany([log(at(2026, 1, 2))])), [3], shape);
    assert.deepEqual(ids(a.WORK_LOG.insertMany([log(at(2025, 12, 2))])), [4], '前に読んだ番号は使わない');
    assert.deepEqual(ids(app.open().WORK_LOG.readRange('id', { from: 2 })), [2, 3, 4], shape);
    assert.deepEqual(sequenceRows(app).slice(1), [['tasks', 0], ['work_logs', 4]], shape);
  }
});

test('連番: 番号を読んでから書き終えるまで、スクリプトのロックを持つ。ロックが取れなければ何も書かない。入れ子でもよい', () => {
  for (const shape of SHAPES) {
    const app = qboot(shape);
    app.open().WORK_LOG.insertMany([log(at(2026, 1, 1))]);   // 区画を作っておく
    const held = [];
    const api = app.globals.Sheets.Spreadsheets;
    const depth = () => app.lock.calls.filter((x) => x === 'tryLock').length - app.lock.calls.filter((x) => x === 'release').length;
    for (const [obj, name] of [[api, 'batchUpdate'], [api.Values, 'append'], [api.Values, 'batchGet']]) {
      const original = obj[name];
      obj[name] = (...args) => { held.push(depth()); return original.apply(obj, args); };
    }
    const t = app.open();
    t.WORK_LOG.insertMany([log(at(2026, 1, 2))]);
    app.c.gssdbWithUserLock_(() => t.WORK_LOG.insertMany([log(at(2026, 1, 3))]));
    app.c.gssdbWithScriptLock_(() => t.WORK_LOG.insertMany([log(at(2026, 1, 4))]));
    t.WORK_LOG.reserveIds(2);
    assert.ok(held.length > 0 && held.every((d) => d === 1), `${shape}: ${held}`);
    assert.equal(depth(), 0);
    app.lock.available = false;
    const before = app.sheetsApi.calls.length;
    assert.throws(() => t.WORK_LOG.insertMany([log(at(2026, 1, 5))]), (e) => e.name === 'GssdbError' && /ほかの人の保存/.test(e.message));
    assert.throws(() => t.WORK_LOG.reserveIds(1), /ほかの人の保存/);
    assert.throws(() => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [log(at(2026, 1, 5))] }], 'u'), /ほかの人の保存/);
    assert.equal(app.sheetsApi.calls.length, before);
  }
});

test('連番: 番号を先に進めてから行を足す。行の書き込みが失敗しても、欠番になるだけで重複しない', () => {
  const app = qboot();
  const values = app.globals.Sheets.Spreadsheets.Values;
  const append = values.append;
  values.append = () => { throw new Error('失敗'); };
  assert.throws(() => app.open().WORK_LOG.insertMany([log(at(2026, 1, 1)), log(at(2026, 1, 2))]), /失敗/);
  values.append = append;
  assert.equal(lastId(app, 'work_logs'), 2);
  assert.deepEqual(ids(app.open().WORK_LOG.insertMany([log(at(2026, 1, 1))])), [3]);
});

test('連番の Sheets API の回数: insertMany は読み 1・書き 2、gssdbWriteBatch_ は番号と行を同じ 1 回で書く', () => {
  const app = qboot();
  const insert = app.count(() => app.open().WORK_LOG.insertMany([log(at(2026, 1, 1))]));
  assert.deepEqual([insert.batchGets, insert.spreadsheetBatchUpdates, insert.appends], [1, 1, 1]);
  const indexed = qboot('SAMPLE_INDEXED_DB');
  indexed.open().WORK_LOG.insertMany([log(at(2026, 1, 1))]);
  const same = indexed.count(() => indexed.open().WORK_LOG.insertMany([log(at(2026, 1, 2))]));
  assert.deepEqual([same.batchGets, same.spreadsheetBatchUpdates, same.appends], [1, 1, 1], '見出し・索引・番号を 1 回で読む');
  const t = app.open();
  t.WORK_LOG.readAll();
  const batch = app.count(() => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [log(at(2026, 1, 2)), log(at(2026, 1, 3))],
    updates: [{ id: 1, changes: { name: 'y' }, expectedVersion: 1 }] }], 'u'));
  assert.deepEqual([batch.batchGets, batch.spreadsheetBatchUpdates, batch.appends], [1, 1, 0]);
  assert.deepEqual([ids(batch.result.inserted[0]), lastId(app, 'work_logs')], [[2, 3], 3]);
});

test('gssdbWriteBatch_ の連番: 同じ表の分が 2 つあっても番号が続く。失敗・版の違いでは番号も進めない', () => {
  for (const shape of SHAPES) {
    const app = qboot(shape);
    const t = app.open();
    const res = app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [log(at(2025, 1, 1)), log(at(2026, 1, 1))] },
      { table: t.TASK, inserts: [{ title: 'a' }] }, { table: app.open().WORK_LOG, inserts: [log(at(2026, 1, 1))] }], 'u');
    assert.deepEqual(plain(res.inserted.map(ids)),[[1, 2], [1], [3]], shape);
    app.sheetsApi.failNextBatchUpdate = true;
    assert.throws(() => app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG, inserts: [log(at(2026, 1, 1))] }], 'u'));
    assert.equal(app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG, inserts: [log(at(2026, 1, 1))],
      updates: [{ id: 1, changes: { name: 'y' }, expectedVersion: 9 }] }], 'u').ok, false);
    assert.equal(lastId(app, 'work_logs'), 3, shape);
    assert.deepEqual(ids(app.open().WORK_LOG.readAll()).sort(), [1, 2, 3], shape);
  }
});

test('reserveIds: 先に取った番号を親と子に使える。取った番号だけを受け入れ、発行していない番号・正の整数でない ID・重複は Error', () => {
  for (const shape of SHAPES) {
    const app = qboot(shape);
    const t = app.open();
    assert.deepEqual(plain(t.WORK_LOG.reserveIds(2)), [1, 2]);
    assert.deepEqual(ids(t.WORK_LOG.insertMany([log(at(2026, 1, 1), { id: 2 }), log(at(2026, 1, 2))])), [2, 3]);
    assert.throws(() => t.WORK_LOG.insertMany([log(at(2026, 1, 1), { id: 9 })]), /ID「9」は、まだ発行していない番号です/);
    for (const id of ['1', 0, -1, 1.5]) {
      assert.throws(() => t.WORK_LOG.insertMany([log(at(2026, 1, 1), { id })]), /正の整数/, String(id));
    }
    assert.throws(() => t.WORK_LOG.insertMany([log(at(2026, 1, 1), { id: 1 }), log(at(2026, 1, 1), { id: 1 })]), /同じ ID「1」が複数/);
    assert.throws(() => t.WORK_LOG.reserveIds(0), /1 以上の整数/);
    assert.throws(() => t.DAY_NOTE.reserveIds(1), /generate が sequential の表だけ/);
    assert.equal(lastId(app, 'work_logs'), 3, shape);
  }
});

test('replaceAll の連番: 渡した ID を残し、無い行に続きの番号を付け、番号をいちばん大きい ID まで進める（小さくしない）', () => {
  for (const shape of SHAPES) {
    const app = qboot(shape);
    app.open().WORK_LOG.replaceAll([log(at(2025, 1, 1), { id: 10 }), log(at(2026, 1, 1)), log(at(2026, 1, 2), { id: 5, deleted: true })]);
    assert.deepEqual(ids(app.open().WORK_LOG.readAll()).sort(), [10, 11], shape);
    assert.equal(lastId(app, 'work_logs'), 11);
    app.open().WORK_LOG.replaceAll([]);
    assert.deepEqual(ids(app.open().WORK_LOG.insertMany([log(at(2026, 1, 1))])), [12], shape);
  }
});

test('DB の準備・索引の作り直しの連番: 番号を、今ある行（削除の行も）のいちばん大きい ID に合わせる。小さくはしない。番号でない ID があれば GssdbError', () => {
  for (const shape of SHAPES) {
    const app = qboot(shape);
    app.open().WORK_LOG.insertMany([log(at(2025, 1, 1)), log(at(2026, 1, 1))]);
    app.open().WORK_LOG.deleteById(2);
    const row = () => app.sheet('_gssdb_sequences').dump().findIndex((r) => r[0] === 'work_logs') + 1;
    app.sheet('_gssdb_sequences').setCell(row(), 2, 0);   // 人が番号を小さくした
    assert.ok(plain(app.c.gssdbPrepareDb_(app.def)).includes('_gssdb_sequences: work_logs の最後の番号 2'), shape);
    app.sheet('_gssdb_sequences').setCell(row(), 2, 50);
    app.c.gssdbRebuildIndexes_(app.def);
    assert.equal(lastId(app, 'work_logs'), 50);
    app.sheet('_gssdb_sequences').setCell(row(), 2, 'こわれた値');
    assert.throws(() => app.open().WORK_LOG.insertMany([log(at(2026, 1, 1))]), (e) => e.name === 'GssdbError' && /正しい番号がありません/.test(e.message));
    app.c.gssdbRebuildIndexes_(app.def);
    assert.equal(lastId(app, 'work_logs'), 2);
  }
  const app = qboot();
  app.sheet('work_logs').setRows([['uuid-x']], 2);
  assert.throws(() => app.c.gssdbPrepareDb_(app.def), (e) => e.name === 'GssdbError' && /work_logs」の 2 行目の ID「uuid-x」が正の整数ではありません/.test(e.message));
});

test('UUID の表を連番に変える手順（docs/adoption.md の 9 章）: 前の定義で読む → ID の列を空にしてDB の準備 → 番号を入れて replaceAll', () => {
  for (const shape of SHAPES) {
    const app = boot({ prepare: false });
    const before = app.gas.get(shape);
    app.c.gssdbPrepareDb_(before);
    const old = () => app.c.gssdbOpen_(before).WORK_LOG;
    old().insertMany([log(at(2025, 12, 1), { name: 'a' }), log(at(2026, 1, 1), { name: 'b' })]);
    const records = plain(old().readAll().map((r) => r.name));
    const renumbered = old().readAll().map((r, i) => ({ ...r, id: i + 1 }));
    const def = { ...before, tables: { ...before.tables, WORK_LOG: { ...before.tables.WORK_LOG, system: SEQUENTIAL } } };
    assert.throws(() => app.c.gssdbPrepareDb_(def), /正の整数ではありません/, shape);
    for (const sheet of app.active.getSheets().filter((s) => s.getName().startsWith('work_logs'))) {
      for (let row = 2; row <= sheet.dump().length; row++) sheet.setCell(row, 1, '');
    }
    app.c.gssdbPrepareDb_(def);
    const open = () => app.c.gssdbOpen_(def).WORK_LOG;
    open().replaceAll(renumbered);
    assert.deepEqual(plain(open().readRange('id').map((r) => [r.id, r.name])), records.map((name, i) => [i + 1, name]), shape);
    assert.deepEqual(ids(open().insertMany([log(at(2026, 1, 2))])), [3], shape);
  }
});

test('連番の記録のシート・行が無ければ、1 から始めずに GssdbError。連番の表が無い定義では、記録のシートを作らない', () => {
  const app = qboot();
  app.sheet('_gssdb_sequences').deleteRow(3);
  assert.throws(() => app.open().WORK_LOG.insertMany([log(at(2026, 1, 1))]), (e) => e.name === 'GssdbError' && /表「work_logs」の正しい番号がありません.*DB の準備/.test(e.message));
  app.active.deleteSheet(app.sheet('_gssdb_sequences'));
  assert.throws(() => app.open().WORK_LOG.insertMany([log(at(2026, 1, 1))]), (e) => e.name === 'GssdbError' && /採番の記録のシート「_gssdb_sequences」がありません/.test(e.message));
  assert.equal(boot().sheet('_gssdb_sequences'), null);
});

test('ctx.renameTable: 採番の記録の表の名前も変え、番号が続く（区画の無い表・区画の表）', () => {
  for (const shape of SHAPES) {
    const app = qboot(shape);
    app.open().WORK_LOG.insertMany([log(at(2026, 1, 1))]);
    const def = { ...app.def, tables: { ...app.def.tables, WORK_LOG: { ...app.def.tables.WORK_LOG, sheetName: 'time_entries' } },
      upgrades: () => [{ id: '1', description: '名前を変える', run: (ss, ctx) => ctx.renameTable('work_logs', 'time_entries') }] };
    app.c.gssdbPrepareDb_(def);
    assert.deepEqual(sequenceRows(app).slice(1), [['tasks', 0], ['time_entries', 1]], shape);
    assert.deepEqual(ids(app.c.gssdbOpen_(def).WORK_LOG.insertMany([log(at(2026, 1, 1))])), [2], shape);
  }
});

test('別のスプレッドシートの区画に足す gssdbWriteBatch_: 本体の番号を先に進めてから、行を書く', () => {
  const other = new FakeSpreadsheet('OTHER_ID', '過去の区画');
  const app = qboot('SAMPLE_PARTITIONED_DB', { others: [other] });
  app.open().WORK_LOG.insertMany([log(at(2025, 1, 1))]);
  const src = app.sheet('work_logs_2025');
  other.insertSheet('work_logs_2025').setRows(src.dump());
  app.active.deleteSheet(src);
  app.sheet('_gssdb_catalog').setCell(2, 3, 'OTHER_ID');
  app.c.gssdbClearCache_(app.open());
  const res = app.count(() => app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG, inserts: [log(at(2025, 2, 1))] }], 'u'));
  assert.deepEqual(ids(res.result.inserted[0]), [2]);
  assert.deepEqual(plain(app.sheetsApi.calls.filter((x) => x.method === 'batchUpdate').slice(-2).map((x) => x.spreadsheetId)), ['TARGET_ID', 'OTHER_ID']);
  assert.deepEqual([lastId(app, 'work_logs'), ids(app.open().WORK_LOG.readAll())], [2, [1, 2]]);
});

const UUID_V7 = /^[0-9a-f]{8}-[0-9a-f]{4}-7[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

test('gssdbNewId_: UUIDv7。先頭が作った時刻（ミリ秒）で、あとに作った ID ほど文字の順で後ろになる。残りは v4 の乱数のまま', () => {
  const { c, gas } = boot({ prepare: false });
  const utilities = gas.get('Utilities');
  const before = Date.now();
  const first = c.gssdbNewId_();
  const after = Date.now();
  assert.match(first, UUID_V7);
  const time = parseInt(first.replace('-', '').slice(0, 12), 16);
  assert.ok(before <= time && time <= after, `${before} <= ${time} <= ${after}`);
  utilities.sleep(1);
  assert.ok(first < c.gssdbNewId_());
  const made = Array.from({ length: 200 }, () => c.gssdbNewId_());
  assert.equal(new Set(made).size, 200, '同じミリ秒に作っても重ならない');
  utilities.getUuid = () => '12345678-9abc-4def-b123-456789abcdef';
  assert.equal(c.gssdbNewId_().slice(14), '7def-b123-456789abcdef');
});

test('uuid（既定）は ID が無ければ UUID を付け、none は必ず要る（数値にすれば正の整数だけ）', () => {
  const uuid = qboot('SAMPLE_DB', { system: { id: { generate: 'uuid' } } });
  assert.match(uuid.open().TASK.insertMany([{ title: 'a' }])[0].id, UUID_V7);
  assert.match(uuid.c.gssdbWriteBatch_([{ table: uuid.open().TASK, inserts: [{ title: 'b' }] }], 'u').inserted[0][0].id, UUID_V7);
  const none = qboot('SAMPLE_DB', { system: { id: { generate: 'none' } } });
  assert.throws(() => none.open().TASK.insertMany([{ title: 'a' }]), /足す行には ID が要ります/);
  assert.throws(() => none.open().TASK.replaceAll([{ title: 'a' }]), /足す行には ID が要ります/);
  assert.throws(() => none.c.gssdbWriteBatch_([{ table: none.open().TASK, inserts: [{ title: 'a' }] }], 'u'), /足す行には ID が要ります/);
  assert.equal(none.open().TASK.insertMany([{ id: 'k1', title: 'a' }])[0].id, 'k1');
  const number = qboot('SAMPLE_DB', { system: { id: { generate: 'none', type: 'number' } } });
  assert.throws(() => number.open().TASK.insertMany([{ id: '7', title: 'a' }]), /ID「7」は正の整数/);
  assert.deepEqual([number.open().TASK.insertMany([{ id: 7, title: 'a' }])[0].id, number.open().TASK.get(7).title], [7, 'a']);
  assert.equal(number.sheet('_gssdb_sequences'), null);
});

test('gssdbNumberKey_: 幅ごとにまとめ、文字の順と数値の順が同じになる', () => {
  const { c } = boot({ prepare: false });
  const keys = [0, 9, 10, 999, 1000, 123456].map((v) => c.gssdbNumberKey_(v));
  assert.deepEqual([...keys].sort(), keys);
  assert.equal(c.gssdbNumberKey_(1000, 1000), c.gssdbNumberKey_(1999, 1000));
  assert.ok(c.gssdbNumberKey_(9999, 1000) < c.gssdbNumberKey_(10000, 1000));
  assert.throws(() => c.gssdbNumberKey_('1'), /0 以上の数値/);
  assert.throws(() => c.gssdbNumberKey_(-1), /0 以上の数値/);
});
