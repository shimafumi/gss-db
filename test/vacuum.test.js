/**
 * 表の整理（vacuum.js の gssdbVacuumTable_）: 取り除く行と結果・前後で読む結果が同じこと・試し実行・索引の作り直し・
 * 途中で止まったときとやり直し・直前に変わったときに止まること・古い rowHint・読むだけの区画。
 * 架空の定義（作業記録を、真偽値の列か開始の年で区画に分けたもの。test/fixtures/sampleDb.js）を使う。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');
const { FakeSpreadsheet } = require('../testing');

/** 定義 name でDB の準備をする。indexed なら、作業記録に記録者の索引を足す */
function vboot({ name = 'SAMPLE_FLAG_PARTITIONED_DB', indexed = false, ...options } = {}) {
  const app = boot({ prepare: false, ...options });
  const base = app.gas.get(name);
  const def = indexed ? { ...base, tables: { ...base.tables, WORK_LOG: { ...base.tables.WORK_LOG, indexes: [{ column: 'recorder' }] } } } : base;
  app.c.gssdbPrepareDb_(def);
  return { ...app, def, open: () => app.c.gssdbOpen_(def), vacuum: (vacuumOptions) => plain(app.c.gssdbVacuumTable_(def, 'WORK_LOG', vacuumOptions)) };
}

const row = (id, extra = {}) => ({ id, recorder: `r-${id}`, name: id, start: new Date(2026, 0, 1), end: null, excluded: false, ...extra });
const ids = (records) => plain(records.map((r) => r.id));
const strip = (records) => plain(records.map(({ _row, ...rest }) => rest));
const part = (partition, removed, remaining, extra = {}) => ({ partition, sheetName: `work_logs_${partition}`, removed, remaining, readOnly: false, ...extra });
/** シートの行（[ID, 削除の列]） */
const rowsOf = (app, sheetName) => {
  const [header, ...rows] = app.sheet(sheetName).dump();
  return rows.map((r) => [r[header.indexOf('id')], r[header.indexOf('deleted')]]);
};
const writesOf = (app) => app.sheetsApi.calls.filter((x) => x.method !== 'batchGet').length;

/** a〜f を足し、a は 2 回しまって戻す・b はしまう・c は消す。active に削除の行が 4 つ、archived に 2 つ残る */
function seed(app) {
  app.open().WORK_LOG.insertMany(['a', 'b', 'c', 'd', 'e', 'f'].map((id) => row(id)), 'u');
  for (const excluded of [true, false, true, false]) app.open().WORK_LOG.update('a', { excluded });
  app.open().WORK_LOG.update('b', { excluded: true });
  app.open().WORK_LOG.deleteById('c');
  return app;
}

/** 読み方ごとの結果（_row を除く） */
function reads(app) {
  const t = () => app.open().WORK_LOG;
  return {
    readAll: strip(t().readAll()),
    active: strip(t().readBy('excluded', false)),
    byRecorder: strip(t().readBy({ recorder: ['r-a', 'r-b', 'r-c', 'r-f'] })),
    range: strip(t().readRange('recorder', { from: 'r-b', to: 'r-f' })),
    get: ['a', 'b', 'c', 'f'].map((id) => { const r = t().get(id); return r ? strip([r])[0] : null; }),
  };
}

/** fn の間の console.warn の数 */
function warnings(fn) {
  const original = console.warn;
  let count = 0;
  console.warn = () => { count++; };
  try {
    return { result: fn(), count };
  } finally {
    console.warn = original;
  }
}

for (const indexed of [false, true]) {
  test(`削除の行をすべて取り除いて詰める。読む結果は _row のほかは同じ（索引${indexed ? 'あり' : 'なし'}）`, () => {
    const app = seed(vboot({ indexed }));
    const before = reads(app);
    assert.deepEqual(app.vacuum(), { done: true, partitions: [part('active', 4, 4), part('archived', 2, 1)] });
    assert.deepEqual(rowsOf(app, 'work_logs_active'), [['d', false], ['e', false], ['f', false], ['a', false]]);
    assert.deepEqual(rowsOf(app, 'work_logs_archived'), [['b', false]]);
    const after = warnings(() => reads(app));
    assert.deepEqual(after.result, before, '値・版・順');
    assert.equal(after.count, 0, '作り直した索引が合う');
    app.sheetsApi.calls.length = 0;
    assert.deepEqual(app.vacuum(), { done: true, partitions: [part('active', 0, 4), part('archived', 0, 1)] });
    assert.equal(writesOf(app), 0, '取り除く行が無ければ、索引も書かない');
  });
}

test('試し実行: 書かず、ロックも取らずに、取り除く行の数を返す', () => {
  const app = seed(vboot({ indexed: true }));
  const sheets = () => app.active.getSheets().map((s) => s.dump());
  const before = plain(sheets());
  app.sheetsApi.calls.length = 0;
  app.lock.calls.length = 0;
  assert.deepEqual(app.vacuum({ dryRun: true }), { done: true, partitions: [part('active', 4, 4), part('archived', 2, 1)] });
  assert.equal(writesOf(app), 0);
  assert.deepEqual(app.lock.calls, []);
  assert.deepEqual(plain(sheets()), before);
  assert.match(app.logs.at(-1)[0], /試し実行（書いていません）[\s\S]*work_logs_active: 取り除く行 4・残る行 4/);
});

test('区画の無い表でも使える。人が足した列は行と一緒に動き、続いた行は 1 つの範囲で取り除く', () => {
  const app = vboot({ name: 'SAMPLE_DB' });
  app.open().WORK_LOG.insertMany(['a', 'b', 'c', 'd', 'e'].map((id) => row(id)), 'u');
  const s = app.sheet('work_logs');
  const memo = s.getLastColumn() + 1;
  s.setCell(1, memo, 'memo');
  for (let r = 2; r <= 6; r++) s.setCell(r, memo, `memo-${r}`);
  for (const id of ['a', 'c', 'd']) app.open().WORK_LOG.deleteById(id);
  app.sheetsApi.calls.length = 0;
  assert.deepEqual(app.vacuum(), { done: true, partitions: [{ partition: null, sheetName: 'work_logs', removed: 3, remaining: 2, readOnly: false }] });
  assert.deepEqual(s.dump().slice(1).map((r) => [r[0], r[memo - 1]]), [['b', 'memo-3'], ['e', 'memo-6']]);
  const [write, ...rest] = app.sheetsApi.calls.filter((x) => x.method !== 'batchGet');
  assert.equal(rest.length, 0);
  assert.deepEqual(plain(write.requests.map((r) => [r.deleteDimension.range.startIndex, r.deleteDimension.range.endIndex])), [[3, 5], [1, 2]], '下から');
});

test('データの行がすべて削除の行でも取り除ける（下に空の行が無いシートでも）。そのあと行を足せる', () => {
  const app = vboot({ name: 'SAMPLE_DB' });
  app.open().WORK_LOG.insertMany(['a', 'b'].map((id) => row(id)), 'u');
  const s = app.sheet('work_logs');
  s.deleteRows(4, s.getMaxRows() - 3);
  for (const id of ['a', 'b']) app.open().WORK_LOG.deleteById(id);
  assert.equal(app.vacuum().partitions[0].removed, 2);
  assert.equal(s.getMaxRows(), 2, '空の行を 1 つ残す');
  app.open().WORK_LOG.insertMany([row('c')], 'u');
  assert.deepEqual(ids(app.open().WORK_LOG.readAll()), ['c']);
});

test('索引の作り直しの前に止まっても、読む結果は正しい。もう一度実行すると、取り除く行が無くても索引を作り直す', () => {
  // 前の索引を残すと読み落とす並び: 索引に載せた最後の行（x の削除の行）の位置に、詰めたあとも同じ ID の行（移って戻った x）が来る
  const app = vboot({ indexed: true });
  app.open().WORK_LOG.insertMany([row('z'), row('p'), row('x')], 'u');
  for (const id of ['z', 'x']) app.open().WORK_LOG.update(id, { excluded: true });
  app.c.gssdbPrepareDb_(app.def);
  app.open().WORK_LOG.insertMany([row('y')], 'u');
  app.open().WORK_LOG.update('x', { excluded: false });
  app.open().WORK_LOG.readBy('recorder', 'r-y');   // 案内をキャッシュに入れる
  // 1 回目の書き込みだけで止める
  assert.equal(app.vacuum({ budgetMs: -3600 * 1000 }).done, false);
  assert.deepEqual(rowsOf(app, 'work_logs_active').map(([id]) => id), ['p', 'y', 'x']);
  const stopped = warnings(() => ids(app.open().WORK_LOG.readBy('recorder', 'r-y')));
  assert.deepEqual(stopped.result, ['y']);
  assert.ok(stopped.count > 0, '索引を使わずに読んだ警告');
  assert.equal(app.vacuum().done, true);
  const fixed = warnings(() => ids(app.open().WORK_LOG.readBy('recorder', 'r-y')));
  assert.deepEqual(fixed, { result: ['y'], count: 0 });
});

test('時間切れ: 1 回の実行で必ず 1 つは進み、繰り返せば終わる。途中のどこでも読む結果は同じ', () => {
  const app = seed(vboot({ indexed: true }));
  const before = reads(app);
  let calls = 0;
  let result;
  do {
    result = app.vacuum({ budgetMs: -3600 * 1000 });
    calls++;
    assert.deepEqual(warnings(() => reads(app)).result, before);
  } while (!result.done && calls < 20);
  assert.equal(calls, 4, '2 つの区画の、行と索引');
  assert.deepEqual(result.partitions.map((p) => p.remaining), [4, 1]);
});

test('離れた範囲が多ければ、下から何回かに分けて取り除く。間に空の行があってもよい', () => {
  const app = vboot({ name: 'SAMPLE_DB' });
  const n = app.gas.get('GSSDB_VACUUM_RANGES') + 20;
  const records = Array.from({ length: n * 2 }, (_, i) => row(`w${i}`, { deleted: i % 2 === 1 }));
  app.open().WORK_LOG.replaceAll(records, 'u');
  const s = app.sheet('work_logs');
  for (let c = 1; c <= s.getLastColumn(); c++) s.setCell(n * 2, c, '');   // 最後の削除の行の上を空の行にする
  app.sheetsApi.calls.length = 0;
  assert.deepEqual(app.vacuum().partitions[0], { partition: null, sheetName: 'work_logs', removed: n, remaining: n - 1, readOnly: false });
  assert.equal(writesOf(app), 2);
  assert.deepEqual(ids(app.open().WORK_LOG.readAll()), records.filter((r) => !r.deleted).slice(0, -1).map((r) => r.id));
});

test('書く直前に行が変わっていれば、何も書かずに止める', () => {
  const app = seed(vboot({ indexed: true }));
  const s = app.sheet('work_logs_active');
  const before = plain(s.dump());
  const { batchGet } = app.globals.Sheets.Spreadsheets.Values;
  let vacuumReads = 0;
  app.globals.Sheets.Spreadsheets.Values.batchGet = (id, options) => {
    // 目録・見出し・案内のあとの、行を読む回のすぐあとに、ほかの人が行を足す
    const response = batchGet(id, options);
    if (options.ranges.every((r) => /![A-Z]+2:[A-Z]+$/.test(r) && r.includes('work_logs')) && ++vacuumReads === 1) s.setCell(s.getLastRow() + 1, 1, 'new');
    return response;
  };
  app.sheetsApi.calls.length = 0;
  try {
    assert.throws(() => app.vacuum(), /行が、読んだあとに変わりました（ほかの書き込みが動いています）/);
  } finally {
    app.globals.Sheets.Spreadsheets.Values.batchGet = batchGet;
  }
  assert.equal(writesOf(app), 0);
  assert.deepEqual(plain(s.dump()).slice(0, before.length), before);
  assert.deepEqual(app.lock.calls.filter((x) => x === 'tryLock').length, app.lock.calls.filter((x) => x === 'release').length, 'ロックを放す');
});

test('書き込みが失敗したら、行も索引も変わらない。もう一度実行すると終わる', () => {
  const app = seed(vboot({ indexed: true }));
  const sheets = () => plain(app.active.getSheets().map((s) => s.dump()));
  const before = sheets();
  app.sheetsApi.failNextBatchUpdate = true;
  assert.throws(() => app.vacuum(), /Sheets API の呼び出しに失敗しました/);
  assert.deepEqual(sheets(), before);
  assert.equal(app.vacuum().done, true);
});

test('整理の前に読んだ rowHint: ずれていても ID で探し直し、違う行に書かない（update・updateMany・deleteById・preload）', () => {
  for (const indexed of [false, true]) {
    const app = seed(vboot({ indexed }));
    const old = Object.fromEntries(app.open().WORK_LOG.readAll().map((r) => [r.id, r]));
    const hint = (id) => ({ expectedVersion: old[id].version, rowHint: old[id]._row, partitionHint: old[id]._partition });
    app.vacuum();
    assert.notEqual(app.open().WORK_LOG.get('a')._row, old.a._row);
    assert.ok(app.open().WORK_LOG.update('a', { name: 'a2' }, hint('a')).ok);
    assert.deepEqual(plain(app.open().WORK_LOG.updateMany([{ id: 'd', changes: { name: 'd2' }, ...hint('d') }, { id: 'b', changes: { name: 'b2' }, ...hint('b') }])
      .map((r) => r.ok)), [true, true]);
    assert.ok(app.open().WORK_LOG.deleteById('e', hint('e')).ok);
    const t = app.open();
    let seen;
    t.WORK_LOG.update('d', { name: 'd3' }, { preload: [{ table: t.WORK_LOG, id: 'f', rowHint: old.f._row, partitionHint: old.f._partition }],
      guard: () => { seen = t.WORK_LOG.get('f').name; } });
    assert.equal(seen, 'f');
    assert.deepEqual(plain(app.open().WORK_LOG.readAll().map((r) => [r.id, r.name])), [['d', 'd3'], ['f', 'f'], ['a', 'a2'], ['b', 'b2']]);
  }
});

test('読むだけの区画には書かない。別のスプレッドシートの区画は、そのスプレッドシートで整理する', () => {
  const other = new FakeSpreadsheet('OTHER_ID', '過去の区画');
  const app = seed(vboot({ others: [other] }));
  const catalog = app.sheet('_gssdb_catalog');
  const at = catalog.dump().findIndex((r) => r[1] === 'archived') + 1;
  other.insertSheet('work_logs_archived').setRows(app.sheet('work_logs_archived').dump());
  app.active.deleteSheet(app.sheet('work_logs_archived'));
  catalog.setCell(at, 3, 'OTHER_ID');
  catalog.setCell(at, 5, 'read_only');   // 目録のキャッシュは消さない（シートから読み直すことも確かめる）
  assert.deepEqual(app.vacuum(), { done: true, partitions: [part('active', 4, 4), part('archived', 0, 3, { readOnly: true })] });
  catalog.setCell(at, 5, 'writable');
  assert.deepEqual(app.vacuum(), { done: true, partitions: [part('active', 0, 4), part('archived', 2, 1)] });
  assert.equal(other.getSheetByName('work_logs_archived').getLastRow(), 2);
});

test('versioned でない表・定義に無い表は Error。区画がまだ無ければ何もしない。ロックが取れなければ GssdbError', () => {
  const app = vboot();
  assert.throws(() => app.c.gssdbVacuumTable_(app.def, 'PERSON'), /versioned の表だけ/);
  assert.throws(() => app.c.gssdbVacuumTable_(app.def, 'NOTHING'), /表「NOTHING」は定義にありません/);
  assert.deepEqual(app.vacuum(), { done: true, partitions: [] });
  app.lock.available = false;
  assert.throws(() => app.vacuum(), /ほかの人の保存が続いています/);
});

test('連番の表: いちばん大きい ID の行を取り除いても、次の番号は続きから付く', () => {
  const app = boot({ prepare: false });
  const base = app.gas.get('SAMPLE_DB');
  const def = { ...base, tables: { ...base.tables, WORK_LOG: { ...base.tables.WORK_LOG, system: { id: { generate: 'sequential' } } } } };
  app.c.gssdbPrepareDb_(def);
  const open = () => app.c.gssdbOpen_(def).WORK_LOG;
  open().insertMany([row(undefined), row(undefined), row(undefined)], 'u');
  open().deleteById(3);
  app.c.gssdbVacuumTable_(def, 'WORK_LOG');
  app.c.gssdbPrepareDb_(def);
  assert.deepEqual(ids(open().insertMany([row(undefined)], 'u')), [4]);
});
