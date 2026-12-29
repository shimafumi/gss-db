/**
 * 0.3.x の隠しシート（legacySheets.js）: 0.3.x の名前・見出し・値の目録・索引・DB の更新の記録を、DB の準備が今の形に直すこと。
 * 架空の定義 SAMPLE_PARTITIONED_INDEXED_DB（作業記録を開始の年で分け、区画の中に索引を持つ。test/fixtures/sampleDb.js）を使う。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');
const { FakeSpreadsheet } = require('../testing');

/** 今の名前 → 0.3.x の名前と見出し */
const LEGACY = {
  _gssdb_catalog: ['_目録', ['表', '区画', 'スプレッドシート', 'シート', '状態', '作成日時']],
  _gssdb_index: ['_索引', ['シート', 'キー', '行', 'ID'], [['work_logs_2025', '2025-05', 2, 'a'], ['work_logs_2026', '2026-05', 2, 'c']]],
  _gssdb_upgrades: ['_DBの更新', ['ID', '内容', '実行日時', '実行者']],
};
const LEGACY_STATES = { writable: '書ける', read_only: '読むだけ' };

/** 変更 u1 を実行済みとして記録した、区画の中の索引の形のスプレッドシート（2025・2026 の区画に 2 行ずつ。2025 は読むだけ） */
function lboot(options = {}) {
  const app = boot({ prepare: false, ...options });
  const calls = [];
  app.gas.get('SAMPLE_UPGRADES').push({ id: 'u1', description: 'U1', run: () => { calls.push('u1'); } });
  const def = { ...app.gas.get('SAMPLE_PARTITIONED_INDEXED_DB'), baseline: { upgradeId: 'u1' } };
  app.c.gssdbPrepareDb_(def);
  const open = () => app.c.gssdbOpen_(def);
  const entry = (id, start) => ({ id, recorder: 'tester', name: id, start, end: null });
  open().WORK_LOG.insertMany([entry('a', new Date(2025, 4, 1)), entry('b', new Date(2025, 5, 1))], 'tester');
  open().WORK_LOG.insertMany([entry('c', new Date(2026, 4, 1)), entry('d', new Date(2026, 5, 1))], 'tester');
  const catalog = app.sheet('_gssdb_catalog');
  catalog.setCell(catalog.dump().findIndex((r) => r[1] === '2025') + 1, 5, 'read_only');
  return { ...app, def, calls, open };
}

/** スプレッドシートの隠しシートを 0.3.x の名前・見出し・値に戻す（0.3.x の gss-db が作ったスプレッドシートにする） */
function toLegacy(ss) {
  for (const [name, [legacy, headers, rows]] of Object.entries(LEGACY)) {
    const sheet = ss.getSheetByName(name);
    if (!sheet) continue;
    sheet.setName(legacy);
    if (rows) sheet.clear();
    sheet.setRows([headers, ...(rows || [])]);
    if (legacy === '_目録') {
      sheet.dump().forEach((r, i) => { if (i > 0) sheet.setCell(i + 1, 5, LEGACY_STATES[r[4]]); });
    }
  }
}

const ids = (records) => plain(records.map((r) => r.id));

test('0.3.x の目録・記録のシートを、ほかの何よりも先に、今の名前・見出し・値に直す（索引は名前だけ直し、中身は作り直す）。実行済みの変更はもう一度実行しない', (ctx) => {
  const warn = ctx.mock.method(console, 'warn', () => {});
  const app = lboot();
  toLegacy(app.active);
  app.c.gssdbClearCache_(app.open());
  assert.throws(() => app.open().WORK_LOG.readAll(),
    (e) => e.name === 'GssdbError' && /目録のシート「_gssdb_catalog」がありません。DB の準備/.test(e.message), '直すまでは読めない');

  const results = plain(app.c.gssdbPrepareDb_(app.def));
  assert.deepEqual(results.slice(0, 5), [
    '_gssdb_catalog: 0.3.x の形から直しました（名前（「_目録」から）・見出し・state の値）',
    '_gssdb_index: 0.3.x の形から直しました（名前（「_索引」から））',
    '_gssdb_upgrades: 0.3.x の形から直しました（名前（「_DBの更新」から）・見出し）',
    '_gssdb_upgrades: 作成済み',
    '実行する DB の更新はありません（すべて実行済み）',
  ]);
  assert.deepEqual(app.calls, [], '記録を見失わないので、u1 はもう一度実行しない');
  for (const [name, [legacy]] of Object.entries(LEGACY)) {
    assert.equal(app.sheet(legacy), null, legacy);
    assert.equal(app.sheet(name).isSheetHidden(), true, name);
  }
  assert.deepEqual(plain(app.sheet('_gssdb_catalog').dump().map((r) => r.slice(0, 5))), [
    ['table', 'partition', 'spreadsheet_id', 'sheet_name', 'state'],
    ['work_logs', '2025', 'TARGET_ID', 'work_logs_2025', 'read_only'],
    ['work_logs', '2026', 'TARGET_ID', 'work_logs_2026', 'writable'],
  ]);
  assert.deepEqual(plain(app.sheet('_gssdb_upgrades').dump().map((r) => r[0])), ['id', 'u1']);

  const t = app.open();
  assert.deepEqual(ids(t.WORK_LOG.readRange('start', { from: new Date(2025, 5, 1), to: new Date(2026, 5, 1) })), ['b', 'c'], '索引を作り直してある');
  assert.equal(warn.mock.callCount(), 0);
  assert.throws(() => app.open().WORK_LOG.update('a', { name: 'x' }), /区画「work_logs_2025」は読むだけです/, '読むだけの区画は読むだけのまま');
  assert.equal(app.open().WORK_LOG.update('c', { name: 'x' }).ok, true);
  assert.ok(!plain(app.c.gssdbPrepareDb_(app.def)).some((line) => line.includes('0.3.x')), '2 回目は直すものが無い');
  assert.deepEqual(plain(app.sheet('_gssdb_index').dump()[0]), ['sheet_name', 'column', 'from', 'to', 'entries']);
});

test('0.3.x の名前と今の名前のシートが両方あれば、何も変えずに GssdbError', () => {
  const app = lboot();
  toLegacy(app.active);
  app.active.insertSheet('_gssdb_upgrades');
  assert.throws(() => app.c.gssdbPrepareDb_(app.def),
    (e) => e.name === 'GssdbError' && /シート「_DBの更新」と「_gssdb_upgrades」の両方があります/.test(e.message));
  assert.ok(app.sheet('_DBの更新'));
  assert.ok(app.sheet('_目録'), '先に確かめるので、ほかのシートも直していない');
  assert.deepEqual(plain(app.sheet('_目録').dump()[0].slice(0, 2)), ['表', '区画']);
});

test('定義でシート名を決めていれば、名前はそのままで見出しだけ直す（0.3.x の既定の名前のシートには触らない）', () => {
  const app = boot({ prepare: false });
  const def = { ...app.gas.get('SAMPLE_DB'), upgradeSheetName: '_migrations', baseline: { upgradeId: 'u1' }, upgrades: () => [{ id: 'u1', description: 'U1', run: () => {} }] };
  app.c.gssdbPrepareDb_(def);
  app.sheet('_migrations').setRows([LEGACY._gssdb_upgrades[1]]);
  const unrelated = app.active.insertSheet('_DBの更新');
  const results = plain(app.c.gssdbPrepareDb_(def));
  assert.deepEqual(results.slice(0, 3), ['_migrations: 0.3.x の形から直しました（見出し）', '_migrations: 作成済み', '実行する DB の更新はありません（すべて実行済み）']);
  assert.deepEqual(plain(app.sheet('_migrations').dump()[0]), ['id', 'description', 'applied_at', 'applied_by']);
  assert.equal(app.sheet('_DBの更新'), unrelated);
});

test('本体でないスプレッドシートの区画: そのスプレッドシートの索引のシートも直す', (ctx) => {
  ctx.mock.method(console, 'warn', () => {});
  const other = new FakeSpreadsheet('OTHER_ID', '過去の区画');
  const app = lboot({ others: [other] });
  const src = app.sheet('work_logs_2025');
  other.insertSheet('work_logs_2025').setRows(src.dump());
  app.active.deleteSheet(src);
  const catalog = app.sheet('_gssdb_catalog');
  catalog.setCell(catalog.dump().findIndex((r) => r[1] === '2025') + 1, 3, 'OTHER_ID');
  app.c.gssdbPrepareDb_(app.def);   // 別のスプレッドシートに索引のシートを作る
  assert.ok(other.getSheetByName('_gssdb_index'));
  toLegacy(app.active);
  toLegacy(other);
  const results = plain(app.c.gssdbPrepareDb_(app.def));
  assert.ok(results.includes('_gssdb_index（スプレッドシート「過去の区画」）: 0.3.x の形から直しました（名前（「_索引」から））'), results.join('\n'));
  assert.equal(other.getSheetByName('_索引'), null);
  app.c.gssdbClearCache_(app.open());
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('start', { from: new Date(2025, 5, 1) })), ['b', 'c', 'd']);
});
