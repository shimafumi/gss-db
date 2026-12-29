/**
 * ID だけで行を探す（get・rowHint の無い update など）: 索引のある表では、ID の索引で、その行だけを読むこと・回数・4 つの形で結果が同じこと。
 * 架空の定義（test/fixtures/sampleDb.js）の作業記録を連番にして使う（uuid・文字の ID は test/index.test.js）。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

const SHAPES = { plain: 'SAMPLE_DB', partition: 'SAMPLE_PARTITIONED_DB', index: 'SAMPLE_INDEXED_DB', both: 'SAMPLE_PARTITIONED_INDEXED_DB' };

const at = (y, m, d) => new Date(y, m - 1, d, 9);

/** 2025-11〜2026-04 の月ごとに 5 行（ID は 1〜30。1 か月 5 つずつ） */
function fboot(shape) {
  const app = boot({ prepare: false });
  const base = app.gas.get(SHAPES[shape]);
  const WORK_LOG = { ...base.tables.WORK_LOG, system: { id: { generate: 'sequential' } } };
  const def = { ...base, tables: { ...base.tables, WORK_LOG } };
  app.c.gssdbPrepareDb_(def);
  const open = () => app.c.gssdbOpen_(def).WORK_LOG;
  for (const [y, m] of [[2025, 11], [2025, 12], [2026, 1], [2026, 2], [2026, 3], [2026, 4]]) {
    open().insertMany([1, 2, 3, 4, 5].map((d) => ({ recorder: 'tester', name: `${m}-${d}`, start: at(y, m, d), createdAt: at(2026, 1, 1) })), 'tester');
  }
  app.c.gssdbPrepareDb_(def);
  open().readBy('id', 1);   // 目録と索引の案内をキャッシュに入れる
  app.sheetsApi.calls.length = 0;
  return { ...app, def, open };
}

/** fn の結果と、読んだ範囲（回ごと） */
function ranges(app, fn) {
  const from = app.sheetsApi.calls.length;
  const result = fn();
  return { result, reads: plain(app.sheetsApi.calls.slice(from).filter((x) => x.method === 'batchGet').map((x) => x.ranges)) };
}

test('get（索引のある表）: 索引で 1 回、その行と索引に載せた最後の行から下で 1 回。読んだ範囲にある行は読まない', () => {
  const app = fboot('index');
  const mid = ranges(app, () => app.open().get(13));
  assert.deepEqual([mid.result.name, mid.result._row], ['1-3', 14]);
  assert.equal(mid.reads.length, 2);
  assert.deepEqual(mid.reads[1], ["'work_logs'!A14:M14", "'work_logs'!A31:M"]);
  assert.equal(app.open().get('13').name, '1-3', '画面から来た文字の ID でもよい');
  const t = app.open();
  t.readRange('start', { from: at(2026, 4, 1) });
  assert.equal(ranges(app, () => t.get(28)).reads.length, 0, '読んだ範囲にあれば読まない');
  // 案内がキャッシュに無ければ、もう 1 回
  app.cache.store.clear();
  assert.equal(ranges(app, () => app.open().get(13)).reads.length, 3);
});

test('get（区画の中の索引）: 全部の区画の索引と行を、同じ 2 回で読む。索引の無い表は全部を読む', () => {
  const app = fboot('both');
  const { result, reads } = ranges(app, () => app.open().get(13));
  assert.deepEqual([result.name, result._partition, result._row], ['1-3', '2026', 4]);
  assert.equal(reads.length, 2);
  assert.deepEqual(reads[1], ["'work_logs_2026'!A4:M4", "'work_logs_2025'!A11:M", "'work_logs_2026'!A21:M"]);
  const plainApp = fboot('plain');
  assert.deepEqual(ranges(plainApp, () => plainApp.open().get(13)).reads, [["'work_logs'"]]);
  const partition = fboot('partition');
  assert.equal(partition.open().get(13).name, '1-3');
});

test('update・updateMany・deleteById: rowHint が無い・外れたとき、索引で探す（読み 2 回）。消した行・無い ID は見つからない', () => {
  for (const shape of ['index', 'both']) {
    const app = fboot(shape);
    const writes = (x) => x.updates + x.spreadsheetBatchUpdates + x.valueBatchUpdates;
    const upd = app.count(() => app.open().update(13, { name: 'a' }, { expectedVersion: 1 }));
    assert.deepEqual([upd.result.record.name, upd.batchGets, writes({ valueBatchUpdates: 0, ...upd })], ['a', 2, 1], shape);
    const partition = shape === 'both' ? '2026' : undefined;
    const missed = ranges(app, () => app.open().update(13, { name: 'b' }, { rowHint: 3, partitionHint: partition }));
    assert.equal(missed.result.record.version, 3);
    assert.equal(missed.reads.length, 3, `${shape}: 外れた rowHint の 1 回と、索引と行の 2 回`);
    const many = app.count(() => app.open().updateMany([{ id: 2, changes: { name: 'c' } }, { id: 28, changes: { name: 'd' } }, { id: 13, changes: { name: 'e' } }]));
    assert.deepEqual([plain(many.result.map((r) => r.ok)), many.batchGets], [[true, true, true], 2], shape);
    const del = app.count(() => app.open().deleteById(13));
    assert.deepEqual([del.result.ok, del.batchGets], [true, 2], shape);
    assert.equal(app.open().get(13), null);
    assert.equal(app.open().get(99), null);
    assert.equal(app.open().get('uuid-x'), null);
    assert.throws(() => app.open().update(13, { name: 'x' }), /見つかりません/);
    assert.throws(() => app.open().deleteById(13), /見つかりません/);
    assert.deepEqual(plain(app.open().updateMany([{ id: 13, changes: { name: 'x' } }, { id: 99, changes: { name: 'x' } }])),
      [{ ok: false, notFound: true }, { ok: false, notFound: true }], shape);
  }
});

test('行が動いていても違う行は返さず、ID 列から探す（区画を移った行・人が並べ替えた行・索引の行がシートの行数より下）', (t) => {
  t.mock.method(console, 'warn', () => {});
  const app = fboot('both');
  app.open().update(2, { start: at(2026, 3, 9) });   // 2025 → 2026 の区画に移る（2025 には削除の行が残る）
  const moved = app.open().get(2);
  assert.deepEqual([moved._partition, moved.name], ['2026', '11-2']);
  assert.equal(app.open().update(2, { name: '移った' }, { partitionHint: '2025', rowHint: 3 }).record.name, '移った', '古い partitionHint でもよい');
  for (let id = 1; id <= 30; id++) assert.equal(app.open().get(id).id, id);

  const sorted = fboot('index');
  const sheet = sorted.sheet('work_logs');
  sheet.setRows([...sheet.dump().slice(1)].reverse(), 2);
  for (let id = 1; id <= 30; id++) assert.equal(sorted.open().get(id).id, id, `並べ替え ${id}`);

  const short = fboot('index');
  short.sheet('work_logs').deleteRows(4, 997);   // 3 行だけのシートにする（索引は 29 行目などを指したまま）
  assert.equal(short.open().get(28), null);
  assert.equal(short.open().get(2).id, 2);
});

test('4 つの形で結果が同じ: 連番の表に足す・ID で直す・区画のキーを変える・消す・ID で読む', () => {
  const strip = (r) => r && plain((({ _row, _partition, updatedAt, ...rest }) => rest)(r));
  const run = (shape) => {
    const { open } = fboot(shape);
    const out = [];
    out.push(...open().insertMany([{ name: 'n1', start: at(2026, 4, 9), createdAt: at(2026, 1, 1) }, { name: 'n2', start: at(2025, 11, 9), createdAt: at(2026, 1, 1) }], 'u').map(strip));
    out.push(strip(open().update(8, { name: '直した' }, { user: 'u' }).record));
    out.push(strip(open().update(3, { start: at(2026, 2, 8) }, { user: 'u' }).record));
    out.push(...open().updateMany([{ id: 3, changes: { name: 'x' } }, { id: 32, changes: { start: at(2027, 1, 1) } }], 'u').map((r) => strip(r.record)));
    out.push(strip(open().deleteById(21, { user: 'u' }).record));
    for (let id = 1; id <= 33; id++) out.push(strip(open().get(id)));
    out.push(open().readRange('id', { from: 5, to: 12 }).map(strip));
    return plain(out);
  };
  const expected = run('plain');
  for (const shape of ['partition', 'index', 'both']) assert.deepEqual(run(shape), expected, shape);
});
