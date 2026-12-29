/**
 * 区画と目録（partitionedTable.js・catalog.js）: 定義の確かめ・区画を作る・目録とキャッシュ・読む区画の絞り方・書き込み・
 * 区画のキーを変える更新・読むだけの区画・違うスプレッドシート・形の変更・区画の無い形と結果が同じこと。
 * 架空の定義 SAMPLE_PARTITIONED_DB（作業記録を開始の年で分ける。test/fixtures/sampleDb.js）を使う。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');
const { FakeSpreadsheet } = require('../testing');

/** 区画の定義でDB の準備をする（区画の無い SAMPLE_DB のDB の準備はしない） */
function pboot(options = {}) {
  const app = boot({ prepare: false, ...options });
  const def = app.gas.get('SAMPLE_PARTITIONED_DB');
  const setupResults = app.c.gssdbPrepareDb_(def);
  return { ...app, def, setupResults, open: () => app.c.gssdbOpen_(def) };
}

const at = (y, m, d, h = 9) => new Date(y, m - 1, d, h);
const entry = (id, start, extra = {}) => ({ id, recorder: 'tester', name: id, start, end: null, ...extra });
const ids = (records) => plain(records.map((r) => r.id));
const NOW = new Date(2026, 11, 22, 12);

/** 2025・2026・2027 の区画に 5 行 */
function seed(app) {
  app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG, inserts: [
    entry('a', at(2025, 12, 31, 23)), entry('b', at(2026, 1, 1, 0)), entry('c', at(2026, 6, 1)), entry('c2', at(2026, 6, 1)), entry('d', at(2027, 1, 1)),
  ] }], 'tester', { now: NOW });
  return app;
}

/** 目録の行（見出しを除く。作成日時を除く） */
const catalogRows = (app) => app.sheet('_gssdb_catalog').dump().slice(1).map((r) => r.slice(0, 5));

/** 目録の区画の行の、ある列を書き換える（人が目録を直す） */
function editCatalog(app, key, column, value) {
  const s = app.sheet('_gssdb_catalog');
  const row = s.dump().findIndex((r) => r[1] === key) + 1;
  s.setCell(row, column, value);
  app.c.gssdbClearCache_(app.open());
}

test('定義の確かめ: 区画は versioned の表だけ。キャッシュする表・key が関数でない・区画の列が無い・削除の列は Error（真偽値の列は使える）', () => {
  const { c, gas } = boot({ prepare: false });
  const base = gas.get('SAMPLE_PARTITIONED_DB.tables.WORK_LOG');
  const open = (patch) => c.gssdbOpen_({ tables: { X: { ...base, ...patch } } });
  assert.throws(() => open({ versioned: false }), /区画（partition）は versioned の表だけ/);
  assert.throws(() => open({ cached: true }), /区画の表はキャッシュできません/);
  assert.throws(() => open({ partition: { column: 'start', key: 'year' } }), /partition.key には、列の値から区画のキー/);
  assert.throws(() => open({ partition: { column: 'nothing', key: String } }), /区画の列「nothing」がありません/);
  assert.throws(() => open({ partition: { column: 'deleted', key: String } }), /削除の列（deleted）は区画の列に使えません/);
  assert.ok(open({ partition: { column: 'excluded', key: String } }).X instanceof gas.get('GssdbPartitionedTable'));
  assert.ok(open({}).X instanceof gas.get('GssdbPartitionedTable'));
});

test('DB の準備: 目録の隠しシートを作る。区画は書くときに作る（読むときは作らず、空）', () => {
  const app = pboot();
  const s = app.sheet('_gssdb_catalog');
  assert.equal(s.isSheetHidden(), true);
  assert.deepEqual(s.dump(), [['table', 'partition', 'spreadsheet_id', 'sheet_name', 'state', 'created_at']]);
  assert.ok(app.setupResults.includes('_gssdb_catalog: 作成'));
  assert.ok(app.setupResults.includes('work_logs: 区画はまだありません（書くときに作ります）'));
  assert.equal(app.sheet('work_logs'), null, '区画の表の sheetName のシートは作らない');
  const t = app.open();
  assert.deepEqual(plain(t.WORK_LOG.readAll()), []);
  assert.deepEqual(plain(t.WORK_LOG.readRange('start', { from: at(2026, 1, 1) })), []);
  assert.deepEqual(catalogRows(app), [], '読むだけでは区画を作らない');
  assert.ok(app.c.gssdbPrepareDb_(app.def).includes('_gssdb_catalog: 作成済み'), '何度実行してもよい');
});

test('区画を作る: スクリプトのロックの中で、シート（見出し・日付の表示形式・固定行）と目録の行を作る。使う側のロックの中からも作れる', () => {
  const app = pboot();
  const t = app.open();
  app.lock.calls.length = 0;
  const [a, b] = t.WORK_LOG.insertMany([entry(undefined, at(2026, 3, 1)), entry(undefined, at(2025, 3, 1))], 'tester');
  assert.deepEqual(app.lock.calls, ['tryLock', 'release', 'tryLock', 'release'], '区画ごとに 1 回ずつロックを取る');
  assert.deepEqual(catalogRows(app), [
    ['work_logs', '2026', 'TARGET_ID', 'work_logs_2026', 'writable'],
    ['work_logs', '2025', 'TARGET_ID', 'work_logs_2025', 'writable'],
  ]);
  assert.equal(typeof app.sheet('_gssdb_catalog').dump()[1][5], 'number', '作成日時は通し番号');
  const s = app.sheet('work_logs_2026');
  assert.deepEqual(s.dump()[0], plain(app.open().WORK_LOG.columns_.map((col) => col.name)));
  assert.equal(s.getFrozenRows(), 1);
  assert.equal(s.columnFormats.get(4), 'yyyy/mm/dd hh:mm:ss', '開始（日時）の表示形式');
  assert.deepEqual([a._row, b._row], [2, 2], '_row はその区画の行番号');
  // 使う側のスクリプトのロックの中から（入れ子なので取り直さない）
  app.lock.calls.length = 0;
  app.c.gssdbWithScriptLock_(() => app.open().WORK_LOG.insertMany([entry(undefined, at(2027, 1, 1))], 'tester'));
  assert.deepEqual(app.lock.calls, ['tryLock', 'release']);
  // 目録にある区画には、ロックを取らない
  app.lock.calls.length = 0;
  app.open().WORK_LOG.insertMany([entry(undefined, at(2027, 2, 1))], 'tester');
  assert.deepEqual(app.lock.calls, []);
});

test('区画を作る: シートを作ったあと目録に足す前に失敗しても、やり直せばそのシートを使って目録に足す', () => {
  const app = pboot();
  app.active.insertSheet('work_logs_2026').setRows([app.open().WORK_LOG.columns_.map((col) => col.name)]);
  app.open().WORK_LOG.insertMany([entry('x', at(2026, 3, 1))], 'tester');
  assert.deepEqual(catalogRows(app), [['work_logs', '2026', 'TARGET_ID', 'work_logs_2026', 'writable']]);
  assert.equal(app.open().WORK_LOG.get('x').name, 'x');
});

test('区画の列が空の行・key が文字列を返さない行は書けない', () => {
  const app = pboot();
  assert.throws(() => app.open().WORK_LOG.insertMany([entry('x', null)], 'tester'), /区画の列「start」が空の行は書けません/);
  const def = { ...app.def, tables: { WORK_LOG: { ...app.def.tables.WORK_LOG, partition: { column: 'start', key: (v) => v.getFullYear() } } } };
  assert.throws(() => app.c.gssdbOpen_(def).WORK_LOG.insertMany([entry('x', at(2026, 1, 1))], 'tester'), /空でない文字列）を返しませんでした/);
  seed(app);
  assert.throws(() => app.open().WORK_LOG.update('b', { start: null }), /区画の列「start」が空の行は書けません/);
});

test('目録とキャッシュ: 目録は CacheService にも置き、区画を作ったとき・gssdbClearCache_ で消す。1 回の実行の中では読み直さない', () => {
  const app = seed(pboot());
  const key = 'sample:master:v1:TARGET_ID:_gssdb_catalog';
  assert.equal(app.cache.store.has(key), false, '区画を作ったら消す');
  const t = app.open();
  const first = app.count(() => t.WORK_LOG.readAll());
  assert.equal(first.batchGets, 2, '目録・区画');
  assert.deepEqual(plain(app.sheetsApi.calls[0].ranges), ["'_gssdb_catalog'"]);
  assert.equal(app.cache.store.has(key), true);
  assert.equal(app.count(() => t.DAY_NOTE.readAll() && t.WORK_LOG.readRange('start')).batchGets, 1, '目録は読み直さない（日のメモだけ）');
  assert.equal(app.count(() => app.open().WORK_LOG.readAll()).batchGets, 1, '次の実行は目録をキャッシュから読む');
  app.c.gssdbClearCache_(app.open());
  assert.equal(app.cache.store.has(key), false);
  app.scriptProperties.SAMPLE_CACHE = 'off';
  app.open().WORK_LOG.readAll();
  assert.equal(app.cache.store.has(key), false, 'cache.enabled が false なら置かない');
});

test('目録: state は writable か read_only。見出しが足りない・同じ区画が 2 行なら GssdbError。目録のシートが無ければDB の準備を案内する', () => {
  const app = seed(pboot());
  editCatalog(app, '2025', 5, '読み専用');
  assert.throws(() => app.open().WORK_LOG.readAll(), (e) => e.name === 'GssdbError' && /2 行目: state「読み専用」は「writable」か「read_only」に/.test(e.message));
  editCatalog(app, '2025', 5, 'writable');
  assert.equal(app.open().WORK_LOG.readAll().length, 5);
  editCatalog(app, '2025', 2, '2026');
  assert.throws(() => app.open().WORK_LOG.readAll(), /区画「2026」が 2 行あります/);
  app.active.deleteSheet(app.sheet('_gssdb_catalog'));
  assert.throws(() => app.open().WORK_LOG.readAll(), (e) => e.name === 'GssdbError' && /目録のシート「_gssdb_catalog」がありません。DB の準備/.test(e.message));
});

test('readRange（区画の列）: キーが key(from)〜key(to) の区画だけを、preload の表と同じ 1 回で読む。境目と年をまたぐ範囲', () => {
  const app = seed(pboot());
  app.open().WORK_LOG.readAll();   // 目録をキャッシュに入れる
  const t = app.open();
  const { result, batchGets } = app.count(() => t.WORK_LOG.readRange('start', { from: at(2025, 12, 31, 0), to: at(2026, 1, 2), preload: [t.DAY_NOTE] }));
  assert.equal(batchGets, 1);
  assert.deepEqual(plain(app.sheetsApi.calls[0].ranges), ["'work_logs_2025'", "'work_logs_2026'", "'day_notes'"]);
  assert.deepEqual(ids(result), ['a', 'b'], '年をまたぐ範囲');
  const f = app.open();
  app.count(() => f.WORK_LOG.readRange('start', { from: at(2026, 1, 1, 0), to: at(2027, 1, 1) }));
  assert.deepEqual(plain(app.sheetsApi.calls[0].ranges), ["'work_logs_2026'", "'work_logs_2027'"], 'to の区画も読む');
  assert.deepEqual(ids(f.WORK_LOG.readRange('start', { from: at(2026, 1, 1, 0), to: at(2027, 1, 1) })), ['b', 'c', 'c2'], 'to と同じ値は入らない');
  assert.deepEqual(ids(f.WORK_LOG.readRange('start', { to: at(2026, 1, 1, 0) })), ['a'], 'from を省く');
  const g = app.open();
  app.count(() => g.WORK_LOG.readRange('start', { from: at(2027, 1, 1) }));
  assert.deepEqual(plain(app.sheetsApi.calls[0].ranges), ["'work_logs_2027'"], 'to を省く');
  assert.deepEqual(plain(app.open().WORK_LOG.readRange('start', { from: at(2030, 1, 1) })), [], '区画が無ければ空');
});

test('区画の列でない列の readRange・readAll・get・readColumns・gssdbLoad_ は、全部の区画を読む（同じスプレッドシートなら 1 回）', () => {
  const app = seed(pboot());
  app.open().WORK_LOG.readAll();
  const all = ["'work_logs_2025'", "'work_logs_2026'", "'work_logs_2027'"];
  const t = app.open();
  assert.equal(app.count(() => t.WORK_LOG.readRange('name', { from: 'b', to: 'd' })).batchGets, 1);
  assert.deepEqual(plain(app.sheetsApi.calls[0].ranges), all);
  assert.deepEqual(ids(t.WORK_LOG.readRange('name', { from: 'b', to: 'd' })), ['b', 'c', 'c2']);
  assert.equal(app.count(() => t.WORK_LOG.get('d').name).result, 'd');
  const f = app.open();
  const loaded = app.count(() => app.c.gssdbLoad_([f.WORK_LOG, f.TASK]));
  assert.equal(loaded.batchGets, 1);
  assert.deepEqual(plain(app.sheetsApi.calls[0].ranges), [...all, "'tasks'"]);
  assert.deepEqual(ids(f.WORK_LOG.readAll()), ['a', 'b', 'c', 'c2', 'd'], '区画のキーの順');
  const columns = app.count(() => app.open().WORK_LOG.readColumns(['name']));
  assert.equal(columns.batchGets, 2, '見出し・列');
  assert.deepEqual(plain(columns.result.map((r) => r.name)), ['a', 'b', 'c', 'c2', 'd']);
});

test('update: rowHint の行を全部の区画で 1 回で読み、ID が合う区画に spreadsheets.batchUpdate 1 回で書く。外れたら ID 列から探す', () => {
  const app = seed(pboot());
  app.open().WORK_LOG.readAll();
  const c = app.open().WORK_LOG.get('c');
  const t = app.open();
  const hit = app.count(() => t.WORK_LOG.update('c', { name: '直した' }, { expectedVersion: 1, rowHint: c._row, preload: [t.TASK] }));
  assert.equal(hit.result.ok, true);
  assert.equal(hit.result.record._row, c._row);
  assert.deepEqual([hit.batchGets, hit.spreadsheetBatchUpdates, hit.updates], [1, 1, 0]);
  assert.deepEqual(plain(app.sheetsApi.calls[0].ranges), [
    "'work_logs_2025'!1:1", `'work_logs_2025'!${c._row}:${c._row}`, "'work_logs_2026'!1:1", `'work_logs_2026'!${c._row}:${c._row}`,
    "'work_logs_2027'!1:1", `'work_logs_2027'!${c._row}:${c._row}`, "'tasks'"]);
  const miss = app.count(() => app.open().WORK_LOG.update('c2', { name: '直した2' }, { expectedVersion: 1, rowHint: 99 }));
  assert.deepEqual([miss.batchGets, miss.spreadsheetBatchUpdates], [3, 1], '見出しと外れた行・ID 列と削除の列・その行');
  const none = app.count(() => app.open().WORK_LOG.update('a', { name: '直した3' }));
  assert.deepEqual([none.batchGets, none.spreadsheetBatchUpdates], [3, 1], '見出し・ID 列と削除の列・その行');
  const read = app.open().WORK_LOG;
  assert.deepEqual([read.get('c').name, read.get('c2').name, read.get('a').name, read.get('c').version], ['直した', '直した2', '直した3', 2]);
  assert.deepEqual(plain(app.open().WORK_LOG.update('c', { name: 'x' }, { expectedVersion: 1 })).conflict, true);
  assert.throws(() => app.open().WORK_LOG.update('none', { name: 'x' }), (e) => e.name === 'GssdbError' && /対象の行が見つかりません/.test(e.message));
});

test('_partition: 区画の表のレコードには、その行がある区画のキーが入る（区画を移った行は新しい区画）', () => {
  const app = seed(pboot());
  const t = app.open().WORK_LOG;
  assert.deepEqual(plain(t.readAll().map((r) => [r.id, r._partition])), [['a', '2025'], ['b', '2026'], ['c', '2026'], ['c2', '2026'], ['d', '2027']]);
  assert.equal(app.open().WORK_LOG.get('c')._partition, '2026');
  assert.deepEqual(plain(app.open().WORK_LOG.readRange('start', { from: at(2027, 1, 1) }).map((r) => r._partition)), ['2027']);
  assert.deepEqual(plain(app.open().WORK_LOG.readColumns(['id']).map((r) => r._partition)), ['2025', '2026', '2026', '2026', '2027']);
  assert.equal(app.open().WORK_LOG.insertMany([entry('e', at(2028, 1, 1))], 'u')[0]._partition, '2028');
  assert.equal(app.open().WORK_LOG.update('b', { name: 'b2' }).record._partition, '2026');
  assert.equal(app.open().WORK_LOG.update('a', { start: at(2027, 5, 1) }).record._partition, '2027', '区画を移った行');
  assert.equal(app.open().WORK_LOG.deleteById('d').record._partition, '2027');
});

test('partitionHint: rowHint の行を、その区画だけで読む（ほかの区画のシートの行数より大きい rowHint でも読める）。無ければ全部の区画で読み、読めなければ ID 列から探す', () => {
  const app = seed(pboot());
  app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG,
    inserts: Array.from({ length: 1100 }, (_, i) => entry(`n${i}`, at(2026, 7, 1))) }], 'tester', { now: NOW });
  const last = app.open().WORK_LOG.get('n1099');
  assert.ok(last._row > app.sheet('work_logs_2025').getMaxRows(), '2025 の区画のシートは 1,000 行');
  const t = app.open();
  t.WORK_LOG.readAll();   // 見出しを読んでおく
  const hinted = app.count(() => t.WORK_LOG.update('n1099', { name: '直した' }, { expectedVersion: 1, rowHint: last._row, partitionHint: last._partition }));
  assert.equal(hinted.result.ok, true);
  assert.deepEqual([hinted.batchGets, hinted.spreadsheetBatchUpdates], [1, 1]);
  assert.deepEqual(plain(app.sheetsApi.calls[0].ranges), [`'work_logs_2026'!${last._row}:${last._row}`], 'その区画の行だけ');
  // partitionHint が無い: 全部の区画で読もうとして失敗し、ID 列から探す
  const n2 = app.open().WORK_LOG.get('n1098');
  const unhinted = app.count(() => app.open().WORK_LOG.update('n1098', { name: '直した' }, { expectedVersion: 1, rowHint: n2._row }));
  assert.equal(unhinted.result.ok, true);
  assert.deepEqual([unhinted.batchGets, unhinted.spreadsheetBatchUpdates], [4, 1], '失敗した 1 回・見出し・ID 列と削除の列・その行');
  // 区画が違う・無い partitionHint: 当たらないので ID 列から探す
  const c = app.open().WORK_LOG.get('c');
  assert.equal(app.open().WORK_LOG.update('c', { name: 'c3' }, { rowHint: c._row, partitionHint: '2027' }).ok, true);
  assert.equal(app.open().WORK_LOG.deleteById('c2', { rowHint: c._row, partitionHint: '1999' }).ok, true);
  const many = app.open().WORK_LOG.updateMany([{ id: 'n1', changes: { name: 'm' }, rowHint: last._row - 1098, partitionHint: '2026' }], 'u');
  assert.equal(many[0].ok, true);
  const read = app.open().WORK_LOG;
  assert.deepEqual([read.get('n1099').name, read.get('n1098').name, read.get('c').name, read.get('c2'), read.get('n1').name], ['直した', '直した', 'c3', null, 'm']);
});

test('update は、定義の列の間に人が足した列（数式など）に触らない', () => {
  const app = seed(pboot());
  const s = app.sheet('work_logs_2026');
  const row = s.dump().slice(1).map((r) => r[0]).indexOf('c') + 2;
  // recorder と name の間に、人が列を入れる（見出し「集計用」、c の行は数式）
  const rows = s.dump().map((values, i) => [...values.slice(0, 2), i === 0 ? '集計用' : i + 1 === row ? '=B2' : '', ...values.slice(2)]);
  s.clear();
  s.setRows(rows);
  app.open().WORK_LOG.update('c', { name: '直した' }, { rowHint: row });
  assert.equal(s.getRange(row, 3).getValues()[0][0], '=B2');
  assert.equal(app.open().WORK_LOG.get('c').name, '直した');
});

test('区画のキーを変える更新: 1 回の batchUpdate で、前の区画の行を論理削除（削除の列と版 +1 だけ）にし、新しい区画（無ければ作る）に同じ ID で足す', () => {
  const app = seed(pboot());
  const before = app.open().WORK_LOG.get('c');
  const t = app.open();
  const { result, spreadsheetBatchUpdates } = app.count(() => t.WORK_LOG.update('c', { start: at(2028, 3, 1), name: '移した' }, { expectedVersion: 1, user: 'mover', rowHint: before._row }));
  assert.equal(spreadsheetBatchUpdates, 1);
  assert.equal(result.ok, true);
  assert.equal('_row' in result.record, false, '移った行の行番号は分からない');
  assert.deepEqual(catalogRows(app).map((r) => r[1]), ['2025', '2026', '2027', '2028']);
  // 前の区画の行: 削除の列と版だけ（更新日時・更新者・name はそのまま）
  const old = app.c.gssdbOpen_({ ...app.def, tables: { OLD: { ...app.def.tables.WORK_LOG, sheetName: 'work_logs_2026', partition: undefined } } }).OLD;
  const oldCells = app.sheet('work_logs_2026').dump()[before._row - 1];
  const header = app.sheet('work_logs_2026').dump()[0];
  const cell = (name) => oldCells[header.indexOf(name)];
  assert.deepEqual([cell('deleted'), cell('version'), cell('name'), cell('updated_by')], [true, 2, 'c', 'tester']);
  assert.equal(old.readAll().some((r) => r.id === 'c'), false, '前の区画では削除の行');
  // 新しい区画の行: 同じ ID・版 +1・作成日時と作成者はそのまま
  const moved = app.open().WORK_LOG.get('c');
  assert.deepEqual([moved.name, moved.version, moved.createdBy, moved.updatedBy, moved.start.getFullYear()], ['移した', 2, 'tester', 'mover', 2028]);
  assert.equal(moved.createdAt.getTime(), before.createdAt.getTime());
  assert.deepEqual(plain(result.record), plain({ ...moved, _row: undefined }), '返したレコードは、読み直したものと同じ（_row を除く）');
  assert.equal(app.open().WORK_LOG.readAll().filter((r) => r.id === 'c').length, 1);
  // 同じ ID が 2 行あっても、ID で探すと削除でない行（新しい区画）を選ぶ。古い rowHint でも同じ
  const again = app.open().WORK_LOG.update('c', { name: 'もう一度' }, { expectedVersion: 2, rowHint: before._row });
  assert.equal(again.ok, true);
  assert.equal(app.open().WORK_LOG.get('c').name, 'もう一度');
  assert.equal(app.open().WORK_LOG.update('c', { name: 'x' }, { expectedVersion: 1 }).conflict, true, '前の版では書けない');
});

test('updateMany・deleteById: 区画を移る行と移らない行を、1 回の batchUpdate で書く。結果は行ごと', () => {
  const app = seed(pboot());
  const t = app.open();
  const rows = Object.fromEntries(app.open().WORK_LOG.readAll().map((r) => [r.id, r._row]));
  const { result, batchGets, spreadsheetBatchUpdates } = app.count(() => t.WORK_LOG.updateMany([
    { id: 'a', changes: { start: at(2026, 2, 1) }, expectedVersion: 1, rowHint: rows.a },
    { id: 'b', changes: { name: 'b2' }, expectedVersion: 1, rowHint: rows.b },
    { id: 'c', changes: { name: 'x' }, expectedVersion: 9, rowHint: rows.c },
    { id: 'none', changes: { name: 'x' } },
  ], 'tester'));
  assert.deepEqual(plain(result).map((r) => [r.ok, r.conflict || r.notFound || r.record.name]), [[true, 'a'], [true, 'b2'], [false, true], [false, true]]);
  assert.deepEqual([spreadsheetBatchUpdates], [1]);
  assert.ok(batchGets <= 3);
  const read = app.open().WORK_LOG;
  assert.deepEqual(ids(read.readRange('start', { from: at(2026, 1, 1, 0), to: at(2027, 1, 1) })), ['b', 'a', 'c', 'c2']);
  const d = read.get('d');
  const del = app.count(() => app.open().WORK_LOG.deleteById('d', { expectedVersion: 1, rowHint: d._row, user: 'deleter' }));
  assert.deepEqual([del.result.ok, del.result.record.deleted, del.result.record.version, del.result.record.updatedBy, del.batchGets, del.spreadsheetBatchUpdates],
    [true, true, 2, 'deleter', 1, 1]);
  const [header, ...rows2027] = app.sheet('work_logs_2027').dump();
  const cell = (name) => rows2027[d._row - 2][header.indexOf(name)];
  assert.deepEqual([cell('deleted'), cell('version'), cell('created_by'), cell('updated_by')], [true, 2, 'tester', 'deleter'], 'onDelete が返した列もシートに書く');
  assert.equal(app.open().WORK_LOG.get('d'), null);
  assert.throws(() => app.open().WORK_LOG.deleteById('d'), (e) => e.name === 'GssdbError');
});

test('gssdbWriteBatch_: 区画をまたぐ追加・更新・区画を移る更新を、ほかの表と一緒に 1 回の batchUpdate で書く', () => {
  const app = seed(pboot());
  const t = app.open();
  t.WORK_LOG.readAll();
  t.DAY_NOTE.readAll();
  const { result, spreadsheetBatchUpdates } = app.count(() => app.c.gssdbWriteBatch_([
    { table: t.WORK_LOG, inserts: [entry('n1', at(2026, 7, 1)), entry('n2', at(2029, 1, 1))],
      updates: [{ id: 'b', changes: { name: 'b2' }, expectedVersion: 1 }, { id: 'a', changes: { start: at(2027, 5, 1) }, expectedVersion: 1 }] },
    { table: t.DAY_NOTE, inserts: [{ id: 'note', recorder: 'tester', date: at(2026, 7, 1, 0), kind: 'x' }] },
  ], 'tester', { now: NOW }));
  assert.equal(result.ok, true);
  assert.equal(spreadsheetBatchUpdates, 1);
  assert.deepEqual(plain(result.updated[0].map((r) => [r.id, r._row !== undefined])), [['b', true], ['a', false]], '移った行には _row が入らない');
  assert.deepEqual(plain(result.inserted[0].map((r) => r.id)), ['n1', 'n2']);
  const read = app.open().WORK_LOG;
  assert.deepEqual(ids(read.readAll()), ['b', 'c', 'c2', 'n1', 'd', 'a', 'n2']);
  assert.equal(read.get('a').version, 2);
  assert.equal(app.open().DAY_NOTE.get('note').kind, 'x');
  // 版が違えば何も書かない
  const f = app.open();
  f.WORK_LOG.readAll();
  const conflict = app.count(() => app.c.gssdbWriteBatch_([{ table: f.WORK_LOG, inserts: [entry('n3', at(2030, 1, 1))],
    updates: [{ id: 'b', changes: { name: 'x' }, expectedVersion: 1 }] }], 'tester'));
  assert.deepEqual([conflict.result.conflict, conflict.spreadsheetBatchUpdates], [true, 0]);
  assert.equal(catalogRows(app).some((r) => r[1] === '2030'), false, '版が違えば区画も作らない');
  // すでにある ID（区画を移る前の削除の行の ID も）は足せない
  assert.throws(() => app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG, inserts: [entry('a', at(2027, 1, 1))] }], 'tester'), /ID「a」はすでにあります/);
});

test('gssdbWriteBatch_: 読んだ区画に無い行の更新は Error（readRange で、その行を含む範囲を読む）。読んだ区画の行は読み直さずに書く', () => {
  const app = seed(pboot());
  const t = app.open();
  t.WORK_LOG.readRange('start', { from: at(2026, 1, 1, 0), to: at(2026, 12, 1) });
  assert.throws(() => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, updates: [{ id: 'a', changes: { name: 'x' } }] }], 'tester'),
    (e) => e.name === 'GssdbError' && /読んだ範囲にありません.*readRange で読んでください/.test(e.message));
  const ok = app.count(() => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, updates: [{ id: 'c', changes: { name: 'x' }, expectedVersion: 1 }] }], 'tester'));
  assert.deepEqual([ok.result.ok, ok.batchGets, ok.spreadsheetBatchUpdates], [true, 0, 1]);
  const all = app.open();
  all.WORK_LOG.readAll();
  assert.throws(() => app.c.gssdbWriteBatch_([{ table: all.WORK_LOG, updates: [{ id: 'none', changes: { name: 'x' } }] }], 'tester'),
    (e) => e.name === 'GssdbError' && /対象の行が見つかりません/.test(e.message), '全部の区画を読んでいれば「見つかりません」');
});

test('gssdbDeleteRecords_: レコードの区画の列の値で区画を決め、ほかの表と一緒に 1 回で消す', () => {
  const app = seed(pboot());
  const t = app.open();
  const records = t.WORK_LOG.readRange('start', { from: at(2025, 1, 1), to: at(2026, 1, 2) });
  const { spreadsheetBatchUpdates } = app.count(() => app.c.gssdbDeleteRecords_([{ table: t.WORK_LOG, records }], 'deleter', { now: NOW }));
  assert.equal(spreadsheetBatchUpdates, 1);
  const [header, ...rows2025] = app.sheet('work_logs_2025').dump();
  assert.deepEqual(plain(rows2025.map((r) => [r[header.indexOf('deleted')], r[header.indexOf('updated_by')]])), [[true, 'deleter']], 'onDelete が返した列も書く');
  assert.deepEqual(ids(t.WORK_LOG.readAll()), ['c', 'c2', 'd'], '手元の読んだ内容からも除く');
  assert.deepEqual(ids(app.open().WORK_LOG.readAll()), ['c', 'c2', 'd']);
});

test('読むだけの区画: 読めるが、追加・更新・削除・区画を移す更新（前・後どちらでも）・replaceAll は GssdbError', () => {
  const app = seed(pboot());
  editCatalog(app, '2025', 5, 'read_only');
  const t = app.open();
  assert.deepEqual(ids(t.WORK_LOG.readRange('start', { to: at(2026, 1, 1, 0) })), ['a']);
  const readOnly = (e) => e.name === 'GssdbError' && /区画「work_logs_2025」は読むだけです/.test(e.message);
  assert.throws(() => app.open().WORK_LOG.insertMany([entry('x', at(2025, 5, 1))], 'tester'), readOnly);
  assert.throws(() => app.open().WORK_LOG.update('a', { name: 'x' }), readOnly);
  assert.throws(() => app.open().WORK_LOG.update('a', { start: at(2026, 5, 1) }), readOnly);
  assert.throws(() => app.open().WORK_LOG.update('b', { start: at(2025, 5, 1) }), readOnly);
  assert.throws(() => app.open().WORK_LOG.deleteById('a'), readOnly);
  assert.throws(() => app.c.gssdbDeleteRecords_([{ table: t.WORK_LOG, records: t.WORK_LOG.readRange('start', { to: at(2026, 1, 1, 0) }) }]), readOnly);
  assert.throws(() => app.open().WORK_LOG.replaceAll([]), /読むだけなので、表「work_logs」を replaceAll できません/);
  assert.equal(app.open().WORK_LOG.update('b', { name: 'b2' }).ok, true, 'ほかの区画は書ける');
});

test('違うスプレッドシートの区画: スプレッドシートごとに 1 回で読む。その中だけなら書けるが、またがる書き込みは Error', () => {
  const other = new FakeSpreadsheet('OTHER_ID', '過去の区画');
  const app = seed(pboot({ others: [other] }));
  const src = app.sheet('work_logs_2025');
  other.insertSheet('work_logs_2025').setRows(src.dump());
  app.active.deleteSheet(src);
  editCatalog(app, '2025', 3, 'OTHER_ID');
  app.open().WORK_LOG.readAll();   // 目録をキャッシュに入れる
  const t = app.open();
  const { batchGets } = app.count(() => t.WORK_LOG.readAll());
  assert.equal(batchGets, 2);
  assert.deepEqual(plain(app.sheetsApi.calls.map((x) => [x.spreadsheetId, x.ranges.length])), [['OTHER_ID', 1], ['TARGET_ID', 2]]);
  assert.deepEqual(ids(t.WORK_LOG.readAll()), ['a', 'b', 'c', 'c2', 'd']);
  assert.equal(app.open().WORK_LOG.update('a', { name: 'a2' }).ok, true, '別のスプレッドシートの中だけなら書ける');
  assert.equal(other.getSheetByName('work_logs_2025').dump()[1][2], 'a2');
  const cross = /違うスプレッドシートにまたがって書けません/;
  assert.throws(() => app.open().WORK_LOG.update('a', { start: at(2026, 5, 1) }), cross);
  const f = app.open();
  f.WORK_LOG.readAll();
  assert.throws(() => app.c.gssdbWriteBatch_([{ table: f.WORK_LOG, updates: [{ id: 'a', changes: { name: 'x' } }, { id: 'b', changes: { name: 'x' } }] }], 'tester'), cross);
  assert.throws(() => app.c.gssdbWriteBatch_([{ table: f.WORK_LOG, updates: [{ id: 'a', changes: { name: 'x' } }] }, { table: f.DAY_NOTE, inserts: [{ id: 'n' }] }], 'tester'), cross);
  assert.equal(app.open().WORK_LOG.get('a').name, 'a2', 'またがる書き込みは何も書かない');
});

test('replaceAll: 行を区画に分けて書く（今の 1 つのシートから区画へ移す）。行が入らない区画は空にする', () => {
  const app = boot();   // 区画の無い形で始める（1 つのシート「work_logs」）
  app.t.WORK_LOG.insertMany([entry('a', at(2025, 5, 1)), entry('b', at(2026, 5, 1)), entry('c', at(2026, 6, 1))], 'tester');
  const def = app.gas.get('SAMPLE_PARTITIONED_DB');
  assert.ok(app.c.gssdbPrepareDb_(def).includes('_gssdb_catalog: 作成'), '最初の表のシートがあるので、今あるスプレッドシートとしてDB の準備する');
  const p = app.c.gssdbOpen_(def);
  p.WORK_LOG.insertMany([entry('old', at(2024, 1, 1))], 'tester');
  p.WORK_LOG.replaceAll(app.fresh().WORK_LOG.readAll(), 'migrator');
  const read = app.c.gssdbOpen_(def).WORK_LOG;
  assert.deepEqual(ids(read.readAll()), ['a', 'b', 'c']);
  assert.deepEqual(plain(app.active.getSheetByName('_gssdb_catalog').dump().slice(1).map((r) => r[1])), ['2024', '2025', '2026']);
  assert.deepEqual(app.sheet('work_logs_2024').dump().length, 1, '行が入らない区画は見出しだけ');
  assert.equal(app.sheet('work_logs').dump().length, 4, '前のシートには触らない');
});

test('形の変更: DB の準備は目録にある全部の区画に列を足す。ctx.sheetsOf は全部の区画のシートを返す', () => {
  const app = seed(pboot());
  const columns = [...app.def.tables.WORK_LOG.columns, { key: 'place', name: 'place', type: 'text' }];
  const def2 = { ...app.def, tables: { ...app.def.tables, WORK_LOG: { ...app.def.tables.WORK_LOG, columns } } };
  const results = plain(app.c.gssdbPrepareDb_(def2));
  for (const y of ['2025', '2026', '2027']) {
    assert.ok(results.includes(`work_logs_${y}: 作成済み（列を追加: place）`), y);
    assert.ok(app.sheet(`work_logs_${y}`).dump()[0].includes('place'));
  }
  const seen = [];
  const def3 = { ...def2, upgrades: () => [{ id: 'u1', description: '区画の列の名前を変える', run: (ss, ctx) => {
    seen.push(...ctx.sheetsOf('WORK_LOG').map((s) => s.getName()), ...ctx.sheetsOf('TASK').map((s) => s.getName()));
    for (const s of ctx.sheetsOf('WORK_LOG')) {
      const col = s.dump()[0].indexOf('place') + 1;
      s.setCell(1, col, 'work_place');
    }
  } }] };
  app.c.gssdbPrepareDb_(def3);
  assert.deepEqual(seen, ['work_logs_2025', 'work_logs_2026', 'work_logs_2027', 'tasks']);
  assert.ok(['2025', '2026', '2027'].every((y) => app.sheet(`work_logs_${y}`).dump()[0].includes('work_place')));
});

test('新しいスプレッドシートか: 最初の表が区画の表なら、目録のシートも sheetName のシートも無いとき（移す前のシートがあれば今あるもの）', () => {
  const make = () => {
    const app = boot({ prepare: false });
    const calls = [];
    const base = app.gas.get('SAMPLE_PARTITIONED_DB');
    const def = { ...base, tables: { WORK_LOG: base.tables.WORK_LOG }, baseline: { upgradeId: 'u1' }, upgrades: () => [{ id: 'u1', description: 'U1', run: () => { calls.push('u1'); } }] };
    return { ...app, def, calls };
  };
  const fresh = make();
  fresh.c.gssdbPrepareDb_(fresh.def);
  assert.deepEqual(plain(fresh.c.gssdbPendingUpgrades_(fresh.def)), [], '新しいスプレッドシートは、基準に含む変更を実行済みとして記録する');
  fresh.c.gssdbPrepareDb_(fresh.def);
  assert.deepEqual(fresh.calls, []);
  const old = make();
  old.active.insertSheet('work_logs');
  old.c.gssdbPrepareDb_(old.def);
  assert.deepEqual(old.calls, ['u1']);
});

test('区画の無い形と結果が同じ: 同じ操作を流して、_row・_partition と更新日時を除いて比べる', () => {
  const run = (partitioned) => {
    const app = boot();
    const def = partitioned ? app.gas.get('SAMPLE_PARTITIONED_DB') : app.gas.get('SAMPLE_DB');
    if (partitioned) app.c.gssdbPrepareDb_(def);
    const open = () => app.c.gssdbOpen_(def);
    const out = [];
    const strip = (records) => plain(records.map(({ _row, _partition, updatedAt, ...rest }) => rest));
    app.c.gssdbWriteBatch_([{ table: open().WORK_LOG, inserts: [
      entry('a', at(2025, 12, 31, 23)), entry('b', at(2026, 1, 1, 0)), entry('c', at(2026, 6, 1)), entry('c2', at(2026, 6, 1)), entry('d', at(2027, 1, 1)),
    ] }], 'tester', { now: NOW });
    out.push(strip(open().WORK_LOG.readRange('start', { from: at(2026, 1, 1, 0), to: at(2027, 1, 1) })));
    out.push(strip(open().WORK_LOG.readRange('start', { from: at(2025, 12, 31) })));
    out.push(strip([open().WORK_LOG.update('c', { start: at(2027, 3, 1) }, { user: 'u' }).record]));
    out.push(strip(open().WORK_LOG.updateMany([{ id: 'a', changes: { name: 'a2' } }, { id: 'b', changes: { start: at(2025, 6, 1) } }], 'u').map((r) => r.record)));
    out.push(strip([open().WORK_LOG.deleteById('d').record]));
    const t = open();
    t.WORK_LOG.readAll();
    out.push(plain(app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry('e', at(2028, 1, 1))],
      updates: [{ id: 'c2', changes: { start: at(2024, 1, 1) } }] }], 'u', { now: NOW }).updated[0].map(({ _row, _partition, ...r }) => r)));
    out.push(strip(open().WORK_LOG.readAll().sort((x, y) => (x.id < y.id ? -1 : 1))));
    out.push(strip(open().WORK_LOG.readRange('start')));
    out.push(strip(open().WORK_LOG.readRange('name', { from: 'b' })));
    out.push(strip(open().WORK_LOG.readBy('start', at(2027, 3, 1))));
    out.push(strip(open().WORK_LOG.readBy('name', 'a2')));
    out.push(strip(open().WORK_LOG.readBy('start', at(2040, 1, 1))));
    out.push(strip(open().WORK_LOG.readBy({ start: [at(2027, 3, 1), at(2025, 6, 1)], excluded: false }).sort((x, y) => (x.id < y.id ? -1 : 1))));
    out.push(strip(open().WORK_LOG.readBy({ name: ['a2', 'b'], start: at(2025, 6, 1) })));
    out.push(plain(open().WORK_LOG.readColumns(['id', 'name']).map((r) => r.id).sort()));
    out.push(strip([open().WORK_LOG.get('c')]));
    // 連番の表（別のシート名にして、上の行と分ける）
    const numbered = { ...def, tables: { WORK_LOG: { ...def.tables.WORK_LOG, sheetName: 'numbered_logs', system: { id: { generate: 'sequential' } } } } };
    app.c.gssdbPrepareDb_(numbered);
    const log = app.c.gssdbOpen_(numbered).WORK_LOG;
    out.push(plain(log.reserveIds(2)));
    out.push(strip(log.insertMany([entry(2, at(2025, 1, 1), { createdAt: NOW }), entry(undefined, at(2026, 1, 1), { createdAt: NOW })], 'u')));
    out.push(strip([log.get(3)]));
    return out;
  };
  assert.deepEqual(run(true), run(false));
});
