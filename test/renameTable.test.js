/**
 * シートの形の変更で表のシート名を変える（upgrade.js の ctx.renameTable）: 1 つのシートの表・区画の表（目録・区画のシート・索引の行）・
 * 途中で失敗したあとのやり直し・渡し方の誤り。
 * 架空の定義（test/fixtures/sampleDb.js）の作業記録（work_logs）を activity_logs にする。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');
const { FakeSpreadsheet } = require('../testing');

const at = (y, m, d) => new Date(y, m - 1, d, 9);
const entry = (id, start) => ({ id, recorder: 'tester', name: id, start, end: null });
const ids = (records) => plain(records.map((r) => r.id));
const RENAME = { id: '20261223-1000-rename-work-logs', description: '作業記録の表の名前を変える',
  run: (ss, ctx) => ctx.renameTable('work_logs', 'activity_logs') };

/** defName の定義でDB の準備をし、2025・2026 に 2 行ずつ足す。renamed: 作業記録のシート名を activity_logs にし、RENAME を足した定義 */
function rboot(defName, options = {}) {
  const app = boot({ prepare: false, ...options });
  const def = app.gas.get(defName);
  app.c.gssdbPrepareDb_(def);
  const open = (d = def) => app.c.gssdbOpen_(d);
  open().WORK_LOG.insertMany([entry('a', at(2025, 5, 1)), entry('b', at(2025, 6, 1))], 'tester');
  open().WORK_LOG.insertMany([entry('c', at(2026, 5, 1)), entry('d', at(2026, 6, 1))], 'tester');
  const renamed = { ...def, tables: { ...def.tables, WORK_LOG: { ...def.tables.WORK_LOG, sheetName: 'activity_logs' } }, upgrades: () => [RENAME] };
  if (gssdbHasIndexes(app, def)) app.c.gssdbPrepareDb_(def);   // 足した行を索引に入れる
  return { ...app, def, renamed, open };
}

const gssdbHasIndexes = (app, def) => app.gas.get('gssdb_hasIndexes_')(def);
/** 索引のシートの、作業記録の行のシート名と項目の数 */
const indexRows = (ss) => plain(ss.getSheetByName('_gssdb_index').dump().slice(1).filter((r) => r[0] !== 'subtasks' && r[1])
  .map((r) => [r[0], r[1], JSON.parse(r[4]).length]));

/** RENAME の変更のすぐあと（DB の準備が索引を作り直す前）の indexRows を、返す配列に入れる */
function watchIndex(app, spreadsheets = [app.active]) {
  const seen = [];
  app.renamed.upgrades = () => [{ ...RENAME, run: (ss, ctx) => {
    const lines = RENAME.run(ss, ctx);
    seen.push(...spreadsheets.map(indexRows));
    return lines;
  } }];
  return seen;
}

test('1 つのシートの表: シート名を変え、索引の行のシート名も直す', () => {
  const app = rboot('SAMPLE_INDEXED_DB');
  const seen = watchIndex(app);
  const results = plain(app.c.gssdbPrepareDb_(app.renamed));
  assert.deepEqual(results.slice(1, 4), ['DB の更新を 1 件実行しました', `${RENAME.id}: ${RENAME.description}`, '  work_logs → activity_logs: シート名を変えました']);
  assert.deepEqual(seen[0], ['id', 'start', 'recorder'].map((column) => ['activity_logs', column, 4]), '作り直す前に、行のシート名を直してある');
  assert.equal(app.sheet('work_logs'), null);
  assert.ok(app.sheet('activity_logs'));
  assert.deepEqual(indexRows(app.active), ['id', 'start', 'recorder'].map((column) => ['activity_logs', column, 4]));
  assert.deepEqual(ids(app.open(app.renamed).WORK_LOG.readRange('start', { from: at(2025, 6, 1), to: at(2026, 5, 2) })), ['b', 'c']);
});

test('区画の表: 目録の table・sheet_name と、全部の区画のシート（別のスプレッドシートのものも）と、その索引の行を変える', () => {
  const other = new FakeSpreadsheet('OTHER_ID', '過去の区画');
  const app = rboot('SAMPLE_PARTITIONED_INDEXED_DB', { others: [other] });
  // 2025 の区画を別のスプレッドシートへ移す（人が移し、目録を書き換えて、DB の準備で索引を作る）
  const src = app.sheet('work_logs_2025');
  other.insertSheet('work_logs_2025').setRows(src.dump());
  app.active.deleteSheet(src);
  const catalog = app.sheet('_gssdb_catalog');
  catalog.setCell(catalog.dump().findIndex((r) => r[1] === '2025') + 1, 3, 'OTHER_ID');
  app.c.gssdbPrepareDb_(app.def);

  const seen = watchIndex(app, [other, app.active]);
  const results = plain(app.c.gssdbPrepareDb_(app.renamed));
  assert.deepEqual(seen, [other, app.active].map((ss, i) => ['id', 'start', 'recorder'].map((column) => [`activity_logs_${2025 + i}`, column, 2])),
    '作り直す前に、行のシート名を直してある');
  assert.deepEqual(results.slice(3, 6), [
    '  _gssdb_catalog: 表「work_logs」を「activity_logs」にしました（区画 2 件）',
    '  work_logs_2025 → activity_logs_2025: 区画「2025」のシート名を変えました',
    '  work_logs_2026 → activity_logs_2026: 区画「2026」のシート名を変えました',
  ]);
  assert.deepEqual(plain(app.sheet('_gssdb_catalog').dump().slice(1).map((r) => r.slice(0, 4))), [
    ['activity_logs', '2025', 'OTHER_ID', 'activity_logs_2025'],
    ['activity_logs', '2026', 'TARGET_ID', 'activity_logs_2026'],
  ]);
  assert.ok(other.getSheetByName('activity_logs_2025'));
  assert.ok(app.sheet('activity_logs_2026'));
  assert.deepEqual(indexRows(other), ['id', 'start', 'recorder'].map((column) => ['activity_logs_2025', column, 2]));
  assert.deepEqual(indexRows(app.active), ['id', 'start', 'recorder'].map((column) => ['activity_logs_2026', column, 2]));
  const t = app.open(app.renamed);
  assert.deepEqual(ids(t.WORK_LOG.readRange('start', { from: at(2025, 6, 1), to: at(2026, 5, 2) })), ['b', 'c']);
  assert.equal(t.WORK_LOG.update('d', { name: 'x' }).ok, true);
  app.open(app.renamed).WORK_LOG.insertMany([entry('e', at(2027, 1, 1))], 'tester');
  assert.ok(app.sheet('activity_logs_2027'), '新しい区画は新しい名前で作る');
});

test('区画の表: 人が付けた名前の区画のシートは、名前を変えない（目録の table だけ変える）', () => {
  const app = rboot('SAMPLE_PARTITIONED_DB');
  app.sheet('work_logs_2025').setName('archive_2025');
  const catalog = app.sheet('_gssdb_catalog');
  catalog.setCell(catalog.dump().findIndex((r) => r[1] === '2025') + 1, 4, 'archive_2025');
  app.c.gssdbPrepareDb_(app.renamed);
  assert.deepEqual(plain(app.sheet('_gssdb_catalog').dump().slice(1).map((r) => [r[0], r[3]])),
    [['activity_logs', 'archive_2025'], ['activity_logs', 'activity_logs_2026']]);
  assert.deepEqual(ids(app.open(app.renamed).WORK_LOG.readAll()), ['a', 'b', 'c', 'd']);
});

test('途中で失敗したあとのやり直し: 名前を変え終えたシート（前の名前が無く、後の名前がある）は、そのまま続ける', () => {
  const app = rboot('SAMPLE_PARTITIONED_DB');
  app.sheet('work_logs_2025').setName('activity_logs_2025');   // 前の実行で、ここまで変えて止まった
  app.c.gssdbPrepareDb_(app.renamed);
  assert.deepEqual(plain(app.sheet('_gssdb_catalog').dump().slice(1).map((r) => [r[0], r[3]])),
    [['activity_logs', 'activity_logs_2025'], ['activity_logs', 'activity_logs_2026']]);
  assert.deepEqual(ids(app.open(app.renamed).WORK_LOG.readAll()), ['a', 'b', 'c', 'd']);
});

test('渡し方の誤り: 前と後が同じは Error。前のシートが無い・後のシートがすでにあれば GssdbError（記録しない）', () => {
  const app = rboot('SAMPLE_DB');
  const run = (from, to) => app.c.gssdbPrepareDb_({ ...app.def, upgrades: () => [{ id: `${from}-${to}`, description: '', run: (ss, ctx) => ctx.renameTable(from, to) }] });
  assert.throws(() => run('work_logs', 'work_logs'), /renameTable: 前と後のシート名を、違う名前で渡してください/);
  assert.throws(() => run('nothing', 'x'), (e) => e.name === 'GssdbError' && /シート「nothing」がありません/.test(e.message));
  assert.throws(() => run('work_logs', 'tasks'), (e) => e.name === 'GssdbError' && /シート「work_logs」の名前を「tasks」にできません（「tasks」がすでにあります）/.test(e.message));
  assert.ok(app.sheet('work_logs'));
  assert.deepEqual(plain(app.sheet('_gssdb_upgrades').dump().slice(1)), []);
});

test('定義の最初の表の名前を変える: 新しいスプレッドシートと取り違えない（記録のシートで分かる）', () => {
  const app = rboot('SAMPLE_DB');
  app.open().TASK.insertMany([{ id: 't1', title: 'x' }], 'tester');
  const up = { id: '20261223-1100-rename-tasks', description: '', run: (ss, ctx) => ctx.renameTable('tasks', 'task_items') };
  const def = { ...app.def, tables: { ...app.def.tables, TASK: { ...app.def.tables.TASK, sheetName: 'task_items' } }, upgrades: () => [up] };
  app.c.gssdbPrepareDb_(def);
  assert.deepEqual(ids(app.open(def).TASK.readAll()), ['t1']);
  assert.deepEqual(plain(app.sheet('_gssdb_upgrades').dump().slice(1).map((r) => r[0])), [up.id]);
});

test('renameTable のすぐあとに sheetsOf を呼べる: 目録を Sheets API で読む前に、書き換えた目録を flush する', () => {
  const app = rboot('SAMPLE_PARTITIONED_DB');
  const { calls } = app.sheetsApi;
  const catalogRows = () => plain(app.sheet('_gssdb_catalog').dump().slice(1).map((r) => [r[0], r[3]]));
  // モックの flush は何もしないので、呼ばれた順と、そのときの目録を、Sheets API の呼び出しと並べて残す
  app.c.SpreadsheetApp.flush = () => { calls.push({ method: 'flush', catalog: catalogRows() }); };
  let names;
  const run = (ss, ctx) => {
    calls.length = 0;
    ctx.renameTable('work_logs', 'activity_logs');
    names = ctx.sheetsOf('WORK_LOG').map((s) => s.getName());
    const readAt = calls.findIndex((x) => x.method === 'batchGet' && x.ranges.some((r) => r.includes('_gssdb_catalog')));
    assert.ok(readAt >= 0, '目録は Sheets API で読む');
    const flushed = calls.slice(0, readAt).filter((x) => x.method === 'flush').at(-1);
    assert.ok(flushed, '目録を読む前に flush する');
    assert.deepEqual(flushed.catalog, [['activity_logs', 'activity_logs_2025'], ['activity_logs', 'activity_logs_2026']], '目録をすべて書き換えたあとに flush する');
  };
  app.c.gssdbPrepareDb_({ ...app.renamed, upgrades: () => [{ ...RENAME, run }] });
  assert.deepEqual(plain(names), ['activity_logs_2025', 'activity_logs_2026']);
});

test('区画の無い表: 名前を変えたあと、返す前に flush する', () => {
  const app = rboot('SAMPLE_INDEXED_DB');
  const flushed = [];
  app.c.SpreadsheetApp.flush = () => { flushed.push(indexRows(app.active).every((r) => r[0] === 'activity_logs')); };
  const run = (ss, ctx) => {
    flushed.length = 0;
    ctx.renameTable('work_logs', 'activity_logs');
    assert.deepEqual(flushed, [true]);
  };
  app.c.gssdbPrepareDb_({ ...app.renamed, upgrades: () => [{ ...RENAME, run }] });
});

/** 区画がまだ 1 つも無い区画の表（DB の準備だけをした）。workLog: 作業記録の定義に重ねるもの */
function emptyBoot(workLog = {}) {
  const app = boot({ prepare: false });
  const sample = app.gas.get('SAMPLE_PARTITIONED_DB');
  const withLog = (extra) => ({ ...sample, tables: { ...sample.tables, WORK_LOG: { ...sample.tables.WORK_LOG, ...workLog, ...extra } } });
  app.c.gssdbPrepareDb_(withLog({}));
  return { ...app, renamed: { ...withLog({ sheetName: 'activity_logs' }), upgrades: () => [RENAME] } };
}

test('区画がまだ 1 つも無い区画の表: 止まらずに、変えるシートが無いことを返す。sheetsOf は空で、新しい区画は新しい名前で作る', () => {
  const app = emptyBoot();
  let sheets;
  const run = (ss, ctx) => {
    const lines = ctx.renameTable('work_logs', 'activity_logs');
    sheets = ctx.sheetsOf('WORK_LOG');
    return lines;
  };
  const results = plain(app.c.gssdbPrepareDb_({ ...app.renamed, upgrades: () => [{ ...RENAME, run }] }));
  assert.deepEqual(results.slice(3, 4), ['  work_logs → activity_logs: 目録に表「work_logs」の区画が無いので、変えるシートはありません']);
  assert.equal(sheets.length, 0);
  assert.deepEqual(plain(app.sheet('_gssdb_upgrades').dump().slice(1).map((r) => r[0])), [RENAME.id]);
  app.c.gssdbOpen_(app.renamed).WORK_LOG.insertMany([entry('a', at(2026, 5, 1))], 'tester');
  assert.ok(app.sheet('activity_logs_2026'));
});

test('区画がまだ 1 つも無い連番の表: 採番の記録の表の名前は変える（変えないと、次に足すときに番号が無くて止まる）', () => {
  const app = emptyBoot({ system: { id: { generate: 'sequential' } } });
  app.c.gssdbPrepareDb_(app.renamed);
  const { id, ...values } = entry('a', at(2026, 5, 1));
  assert.deepEqual(ids(app.c.gssdbOpen_(app.renamed).WORK_LOG.insertMany([values], 'tester')), [1]);
});

test('区画の表の目録を書き換え終えたあとのやり直し: 止まらずに終わる', () => {
  const app = rboot('SAMPLE_PARTITIONED_DB');
  app.c.gssdbPrepareDb_(app.renamed);
  app.c.gssdbPrepareDb_({ ...app.renamed, upgrades: () => [{ ...RENAME, id: 'again' }] });
  assert.deepEqual(ids(app.open(app.renamed).WORK_LOG.readAll()), ['a', 'b', 'c', 'd']);
});

test('区画に移す前の 1 つのシートがあれば、定義が区画の表でも、そのシートの名前を変える', () => {
  const app = emptyBoot();
  app.active.insertSheet('work_logs');
  app.c.gssdbPrepareDb_(app.renamed);
  assert.equal(app.sheet('work_logs'), null);
  assert.ok(app.sheet('activity_logs'));
});

test('区画の表でも、目録の見出しが壊れていれば「区画が無い」とせずに止まる', () => {
  const app = emptyBoot();
  app.sheet('_gssdb_catalog').setCell(1, 1, 'x');
  assert.throws(() => app.c.gssdbPrepareDb_(app.renamed), (e) => e.name === 'GssdbError');
  assert.deepEqual(plain(app.sheet('_gssdb_upgrades').dump().slice(1)), []);
});
