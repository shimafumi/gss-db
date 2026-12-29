/**
 * 表の 4 つの形（どれも無い・区画だけ・索引だけ・区画の中の索引）: 同じ操作で結果が同じこと・Sheets API の回数・
 * 区画の中の索引（読む範囲・区画を移る更新・逃げ道・DB の準備）。
 * 架空の定義（test/fixtures/sampleDb.js）の作業記録を、4 つの形で開く:
 * SAMPLE_DB・SAMPLE_PARTITIONED_DB（開始の年の区画）・SAMPLE_INDEXED_DB（開始と記録者の索引）・SAMPLE_PARTITIONED_INDEXED_DB（両方）。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');
const { FakeSpreadsheet } = require('../testing');

const SHAPES = {
  plain: 'SAMPLE_DB',
  partition: 'SAMPLE_PARTITIONED_DB',
  index: 'SAMPLE_INDEXED_DB',
  both: 'SAMPLE_PARTITIONED_INDEXED_DB',
};

/** 形の定義でDB の準備をする */
function sboot(shape, options = {}) {
  const app = boot({ prepare: false, ...options });
  const def = app.gas.get(SHAPES[shape]);
  app.c.gssdbPrepareDb_(def);
  return { ...app, def, open: () => app.c.gssdbOpen_(def) };
}

const at = (y, m, d, h = 9) => new Date(y, m - 1, d, h);
// 作成日時を決めておく（insertMany は省くと今の時刻にするので、形ごとの実行で秒がずれる）
const entry = (id, start, extra = {}) => ({ id, recorder: 'tester', name: id, start, end: null, createdAt: new Date(2026, 0, 1), ...extra });
const ids = (records) => plain(records.map((r) => r.id));
const strip = (records) => plain(records.map(({ _row, _partition, updatedAt, ...rest }) => rest));
const NOW = new Date(2026, 11, 22, 12);
/** seed で足す月（2025-11〜2027-02） */
const MONTHS = [[2025, 11], [2025, 12], ...Array.from({ length: 12 }, (_, i) => [2026, i + 1]), [2027, 1], [2027, 2]];
const key = (y, m) => `${y}-${String(m).padStart(2, '0')}`;

/** 月ごとに別の実行で 2 行ずつ足す（ID は「年-月a」「年-月b」） */
function seed(app) {
  for (const [y, m] of MONTHS) {
    app.open().WORK_LOG.insertMany([entry(`${key(y, m)}a`, at(y, m, 5)), entry(`${key(y, m)}b`, at(y, m, 20))], 'tester');
  }
  app.open().WORK_LOG.readAll();   // 目録をキャッシュに入れる（区画の形）
  return app;
}

/** 索引のシートの、データのシート sheetName の開始のページの項目 */
const startEntries = (app, sheetName, ss = app.active) => plain(ss.getSheetByName('_gssdb_index').dump()
  .filter((r) => r[0] === sheetName && r[1] === 'start').flatMap((r) => JSON.parse(r[4])));

/** fn の中の console.warn を集める */
function captureWarn(fn) {
  const warns = [];
  const original = console.warn;
  console.warn = (...args) => { warns.push(args.join(' ')); };
  try {
    return { result: fn(), warns };
  } finally {
    console.warn = original;
  }
}

test('4 つの形で結果が同じ: 範囲を読む（区画の境目・年をまたぐ・索引で絞る）・足す・直す・区画のキーを変える・消す・gssdbWriteBatch_', () => {
  const run = (shape) => {
    const app = seed(sboot(shape));
    const out = [];
    const read = (column, range) => out.push(strip(app.open().WORK_LOG.readRange(column, range)));
    read('start', { from: at(2025, 12, 31), to: at(2026, 1, 6) });            // 区画の境目・年をまたぐ
    read('start', { from: at(2026, 4, 1) });                                  // 索引で絞る（区画を 2 つ）
    read('start', { from: at(2026, 2, 10), to: at(2026, 4, 1) });
    read('start', { from: at(2024, 1, 1) });                                  // いちばん小さい値より前
    read('start', { from: at(2028, 1, 1) });                                  // いちばん大きい値より後
    read('start', { to: at(2026, 1, 1) });                                    // from を省く
    read('name', { from: '2026-06', to: '2026-08' });                         // 区画・索引の列でない列
    out.push(strip(app.open().WORK_LOG.insertMany([entry('n1', at(2026, 12, 21)), entry('n2', at(2028, 3, 1))], 'u')));
    out.push(strip([app.open().WORK_LOG.update('2026-03a', { name: '直した' }, { user: 'u', expectedVersion: 1 }).record]));
    out.push(strip([app.open().WORK_LOG.update('2026-03b', { start: at(2026, 9, 9) }, { user: 'u' }).record]));    // 索引の列を変える
    out.push(strip([app.open().WORK_LOG.update('2025-11a', { start: at(2026, 7, 7) }, { user: 'u' }).record]));    // 区画のキーを変える
    out.push(strip(app.open().WORK_LOG.updateMany([
      { id: '2026-01a', changes: { start: at(2027, 1, 30) } }, { id: '2026-01b', changes: { name: 'x' } }, { id: 'none', changes: { name: 'x' } },
    ], 'u').map((r) => r.record || r)));
    out.push(strip([app.open().WORK_LOG.deleteById('2026-05a').record]));
    const t = app.open();
    t.WORK_LOG.readRange('start', { from: at(2026, 10, 1) });
    out.push(plain(app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry('n3', at(2026, 11, 30)), entry('n4', at(2029, 1, 1))],
      updates: [{ id: '2026-10a', changes: { name: 'y' } }, { id: '2026-11a', changes: { start: at(2025, 12, 1) } }] }], 'u', { now: NOW })
      .updated[0].map(({ _row, _partition, ...r }) => r)));
    const d = app.open();
    app.c.gssdbDeleteRecords_([{ table: d.WORK_LOG, records: d.WORK_LOG.readRange('start', { from: at(2026, 12, 1), to: at(2027, 1, 1) }) }]);
    for (const from of [at(2025, 1, 1), at(2025, 12, 1), at(2026, 7, 1), at(2026, 9, 1), at(2027, 1, 1), at(2028, 1, 1)]) {
      read('start', { from });
    }
    out.push(strip(app.open().WORK_LOG.readAll().sort((x, y) => (x.id < y.id ? -1 : 1))));
    out.push(plain(app.open().WORK_LOG.readColumns(['id', 'name']).map((r) => r.id).sort()));
    out.push(strip([app.open().WORK_LOG.get('2026-11a'), app.open().WORK_LOG.get('2026-05a')].filter(Boolean)));
    return out;
  };
  const expected = run('plain');
  assert.deepEqual(ids(expected[1]).slice(0, 3), ['2026-04a', '2026-04b', '2026-05a'], '流した操作の確かめ');
  for (const shape of ['partition', 'index', 'both']) {
    assert.deepEqual(run(shape), expected, shape);
  }
});

test('Sheets API の回数（形ごと。目録と索引の案内はキャッシュにある）: readRange・insertMany・update（rowHint）・readRange のあとの gssdbWriteBatch_', () => {
  const measure = (shape) => {
    const app = seed(sboot(shape));
    const out = {};
    const recent = (t) => t.WORK_LOG.readRange('start', { from: at(2027, 2, 1), preload: [t.TASK] });
    out.readRange = app.count(() => recent(app.open())).batchGets;
    const same = app.count(() => app.open().WORK_LOG.insertMany([entry('x', at(2027, 2, 25))], 'tester'));
    out.insertSameKey = [same.batchGets, same.spreadsheetBatchUpdates + same.appends];
    const row = app.open().WORK_LOG.get('2027-02a')._row;
    const upd = app.count(() => app.open().WORK_LOG.update('2027-02a', { name: 'z' }, { expectedVersion: 1, rowHint: row }));
    out.updateRowHint = [upd.batchGets, upd.updates + upd.spreadsheetBatchUpdates];
    const t = app.open();
    recent(t);
    const batch = app.count(() => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry('y', at(2027, 2, 26))],
      updates: [{ id: '2027-02b', changes: { name: 'w' }, expectedVersion: 1 }] }], 'tester'));
    out.batchAfterRange = [batch.batchGets, batch.spreadsheetBatchUpdates];
    // キャッシュが無いとき（区画の形は目録、索引の形は案内を読む 1 回が増える）
    app.cache.store.clear();
    out.readRangeNoCache = app.count(() => recent(app.open())).batchGets;
    return out;
  };
  assert.deepEqual(
    Object.fromEntries(Object.keys(SHAPES).map((shape) => [shape, measure(shape)])),
    {
      plain: { readRange: 1, insertSameKey: [1, 1], updateRowHint: [1, 1], batchAfterRange: [0, 1], readRangeNoCache: 1 },
      partition: { readRange: 1, insertSameKey: [1, 1], updateRowHint: [1, 1], batchAfterRange: [0, 1], readRangeNoCache: 2 },
      index: { readRange: 2, insertSameKey: [1, 1], updateRowHint: [1, 1], batchAfterRange: [0, 1], readRangeNoCache: 3 },
      both: { readRange: 2, insertSameKey: [1, 1], updateRowHint: [1, 1], batchAfterRange: [0, 1], readRangeNoCache: 4 },
    });
});

test('区画の中の索引: 区画ごとに索引を持ち、区画がいくつあっても、索引で 1 回・行で 1 回で読む', () => {
  const app = seed(sboot('both'));
  app.c.gssdbPrepareDb_(app.def);
  assert.deepEqual(startEntries(app, 'work_logs_2027').map((e) => e.slice(1)), [[2, '2027-01a'], [3, '2027-01b'], [4, '2027-02a'], [5, '2027-02b']], '行は区画のシートの行番号');
  const range = { from: at(2026, 11, 1), to: at(2027, 1, 10) };
  app.open().WORK_LOG.readRange('start', range);   // 目録と案内をキャッシュに入れる
  const t = app.open();
  const { result, batchGets } = app.count(() => t.WORK_LOG.readRange('start', { ...range, preload: [t.DAY_NOTE] }));
  assert.equal(batchGets, 2);
  const [first, second] = plain(app.sheetsApi.calls.map((x) => x.ranges));
  assert.deepEqual(first.filter((r) => !r.startsWith("'_gssdb_index'")), ["'work_logs_2026'!1:1", "'work_logs_2027'!1:1", "'day_notes'"]);
  assert.deepEqual(second, ["'work_logs_2026'!A22:M24", "'work_logs_2027'!A2:M2", "'work_logs_2026'!A25:M", "'work_logs_2027'!A5:M"], '当たる行と、最後の行から下');
  assert.deepEqual(ids(result), ['2026-11a', '2026-11b', '2026-12a', '2026-12b', '2027-01a']);
  // 読んだ範囲に入る readRange は読み直さない
  assert.equal(app.count(() => t.WORK_LOG.readRange('start', { from: at(2026, 12, 1), to: at(2027, 1, 1) })).batchGets, 0);
  // 区画の列でない列の条件: 全部の区画を、同じ 2 回で引く
  app.open().WORK_LOG.readBy('recorder', 'nobody');   // 2025 の案内もキャッシュに入れる
  assert.equal(app.count(() => app.open().WORK_LOG.readBy('recorder', 'nobody')).batchGets, 2);
});

test('区画の中の索引: 区画を移る更新は、索引を書かず、ロックも取らない（行き先の、まだ索引に無い行になる）。区画の中で値を変えるときは索引も書く', () => {
  const app = seed(sboot('both'));
  app.c.gssdbPrepareDb_(app.def);
  app.open().WORK_LOG.readBy('recorder', 'nobody');   // 目録と案内をキャッシュに入れる
  const before = plain(app.sheet('_gssdb_index').dump());
  const locks = () => app.lock.calls.filter((x) => x === 'tryLock').length;
  const from = locks();
  const read = (...range) => ids(app.open().WORK_LOG.readRange('start', { from: at(...range[0]), to: at(...range[1]) }));
  assert.equal(app.open().WORK_LOG.deleteById('2027-01b').ok, true);
  assert.deepEqual([plain(app.sheet('_gssdb_index').dump()), locks() - from], [before, 0], '消すとき');
  app.open().WORK_LOG.update('2025-11a', { start: at(2027, 6, 1) }, { rowHint: 2 });
  assert.deepEqual(plain(app.sheet('_gssdb_index').dump()), before, '区画を移るとき');
  assert.deepEqual([read([2025, 11, 1], [2025, 12, 1]), read([2027, 5, 1], [2027, 7, 1])], [['2025-11b'], ['2025-11a']]);
  assert.equal(app.open().WORK_LOG.get('2025-11a')._partition, '2027', '前の区画の削除の行ではなく、移った行');
  // 移った行を、もう一度直す・戻す
  app.open().WORK_LOG.update('2025-11a', { start: at(2027, 7, 2) });
  app.open().WORK_LOG.update('2025-11a', { start: at(2025, 11, 5) });
  assert.deepEqual([read([2025, 11, 1], [2025, 12, 1]), read([2027, 5, 1], [2027, 8, 1])], [['2025-11a', '2025-11b'], []]);
  // 区画の中で値を変える
  const moved = app.count(() => app.open().WORK_LOG.update('2026-01b', { start: at(2026, 12, 31) }, { rowHint: 3, partitionHint: '2026' }));
  assert.deepEqual([moved.batchGets, moved.spreadsheetBatchUpdates], [2, 1]);
  assert.deepEqual(startEntries(app, 'work_logs_2026').filter((e) => e[1] === 3).map((e) => e[2]), ['2026-01b', '2026-01b'], '前の値の項目は残る');
  assert.deepEqual([read([2026, 1, 1], [2026, 2, 1]), read([2026, 12, 30], [2027, 1, 1])], [['2026-01a'], ['2026-01b']]);
  // gssdbWriteBatch_: 一部だけを読んだあとに、移す・足す・読んでいない行を直す（1 回で書く）
  const t = app.open();
  t.WORK_LOG.readRange('start', { from: at(2027, 2, 1) });
  const batch = app.count(() => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry('m', at(2027, 8, 1))],
    updates: [{ id: '2027-02b', changes: { start: at(2029, 1, 1) } }, { id: '2026-03a', changes: { name: 'x' }, expectedVersion: 1 }] }], 'tester', { now: NOW }));
  assert.equal(batch.result.ok, true);
  assert.deepEqual(read([2027, 6, 1], [2030, 1, 1]), ['m', '2027-02b']);
  assert.equal(app.open().WORK_LOG.get('2026-03a').name, 'x');
});

test('区画の中の索引: 1 つの区画にまだ索引に無い行が 100 行たまったら、その区画の索引に入れる', () => {
  const app = seed(sboot('both'));
  app.open().WORK_LOG.insertMany(Array.from({ length: 120 }, (_, i) => entry(`x${i}`, at(2026, 1 + (i % 12), 1))), 'tester');
  assert.deepEqual([startEntries(app, 'work_logs_2026').length, startEntries(app, 'work_logs_2027').length], [144, 0]);
  const t = app.open();
  t.WORK_LOG.readRange('start', { from: at(2027, 1, 1) });
  app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: Array.from({ length: 100 }, (_, i) => entry(`y${i}`, at(2027, 3, 1))) }], 'tester', { now: NOW });
  assert.equal(startEntries(app, 'work_logs_2027').length, 104);
});

test('区画の中の索引が合わないとき: その区画だけ console.warn を出して全部を読む（3 回目）。索引の作り直しで区画ごとに作り直す', () => {
  const app = seed(sboot('both'));
  app.c.gssdbPrepareDb_(app.def);
  const expected = ['2026-04a', '2026-04b', '2027-01a'];
  const pick = (records) => ids(records).filter((id) => expected.includes(id));
  const read = () => captureWarn(() => app.count(() => app.open().WORK_LOG.readRange('start', { from: at(2026, 4, 1), to: at(2027, 1, 10) })));
  read();   // 目録と案内をキャッシュに入れる
  app.sheet('work_logs_2026').deleteRow(3);   // 人が上の行を消す
  const broken = read();
  assert.deepEqual([broken.result.batchGets, pick(broken.result.result), broken.warns.length], [3, expected, 1]);
  assert.match(broken.warns[0], /表「work_logs_2026」の索引が、今のシートと合いません/);
  assert.deepEqual(plain(app.sheetsApi.calls[2].ranges), ["'work_logs_2026'"], '合わない区画だけを読む');
  const results = plain(app.c.gssdbRebuildIndexes_(app.def));
  for (const y of ['2025', '2026', '2027']) {
    assert.ok(results.some((line) => line.startsWith(`_gssdb_index: work_logs_${y} の索引を作り直しました`)), y);
  }
  read();
  const fixed = read();
  assert.deepEqual([fixed.result.batchGets, pick(fixed.result.result), fixed.warns.length], [2, expected, 0]);
});

test('区画の中の索引: 形の変更（列を足す）は全部の区画に行い、別のスプレッドシートの区画には、そのスプレッドシートに索引のシートを作る', () => {
  const other = new FakeSpreadsheet('OTHER_ID', '過去の区画');
  const app = seed(sboot('both', { others: [other] }));
  // 2025 の区画を別のスプレッドシートへ移す（人が移し、目録を書き換える）
  const src = app.sheet('work_logs_2025');
  other.insertSheet('work_logs_2025').setRows(src.dump());
  app.active.deleteSheet(src);
  const catalog = app.sheet('_gssdb_catalog');
  catalog.setCell(catalog.dump().findIndex((r) => r[1] === '2025') + 1, 3, 'OTHER_ID');
  const columns = [...app.def.tables.WORK_LOG.columns, { key: 'place', name: 'place', type: 'text' }];
  const def2 = { ...app.def, tables: { ...app.def.tables, WORK_LOG: { ...app.def.tables.WORK_LOG, columns } } };
  const results = plain(app.c.gssdbPrepareDb_(def2));
  for (const y of ['2025', '2026', '2027']) {
    assert.ok(results.includes(`work_logs_${y}: 作成済み（列を追加: place）`), y);
  }
  assert.ok(results.includes('_gssdb_index: 作成（スプレッドシート「過去の区画」）'));
  const own = () => startEntries(app, 'work_logs_2025', other).map((e) => e.slice(1));
  assert.deepEqual(own(), [[2, '2025-11a'], [3, '2025-11b'], [4, '2025-12a'], [5, '2025-12b']]);
  assert.deepEqual(startEntries(app, 'work_logs_2025'), [], '本体の索引のシートには、もう無い');
  const open = () => app.c.gssdbOpen_(def2);
  assert.deepEqual(ids(open().WORK_LOG.readRange('start', { from: at(2025, 12, 1), to: at(2026, 2, 1) })),
    ['2025-12a', '2025-12b', '2026-01a', '2026-01b']);
  open().WORK_LOG.update('2025-12b', { start: at(2025, 10, 1) });   // 別のスプレッドシートの中だけの書き込み
  assert.deepEqual(own()[0], [5, '2025-12b']);
});
