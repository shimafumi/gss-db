/**
 * 索引（indexSheet.js・indexRead.js・indexWrite.js）: 定義の確かめ・DB の準備と作り直し・足した行をあとでまとめて索引に入れること・
 * readRange と readBy の読む範囲・索引の列を変える更新・ロック・索引が合わないときの逃げ道・索引の無い形と結果が同じこと。
 * 架空の定義 SAMPLE_INDEXED_DB（作業記録に開始と記録者の索引、サブタスクに親のタスクの索引。test/fixtures/sampleDb.js）を使う。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { createHash } = require('node:crypto');
const { boot, plain } = require('./helpers/boot');

/** 定義 name でDB の準備をする */
function iboot(name = 'SAMPLE_INDEXED_DB', patch = (def) => def) {
  const app = boot({ prepare: false });
  const def = patch(app.gas.get(name));
  const setupResults = plain(app.c.gssdbPrepareDb_(def));
  return { ...app, def, setupResults, open: () => app.c.gssdbOpen_(def) };
}

/** 2026-01-01 から n 日後の 9 時 */
const day = (n, h = 9) => new Date(2026, 0, 1 + n, h);
// 作成日時は決めた値にする（省くと今の時刻が入り、形ごとの実行で比べた結果がずれるため）
const entry = (i, extra = {}) => ({ id: `w${i}`, recorder: `r${i % 7}`, name: `n${i}`, start: day(i), end: null, createdAt: new Date(2026, 0, 1), ...extra });
const entries = (from, to, extra) => Array.from({ length: to - from }, (_, k) => entry(from + k, extra));
const ids = (records) => plain(records.map((r) => r.id));
const strip = (records) => plain(records.map(({ _row, _partition, updatedAt, ...rest }) => rest));

/** 索引のシートの、データのシート sheetName のページ・記録（entries は JSON を読んだもの） */
const indexRows = (app, sheetName = 'work_logs') => plain(app.sheet('_gssdb_index').dump().slice(1))
  .filter((r) => r[0] === sheetName).map(([, column, from, to, text]) => ({ column, from, to, entries: JSON.parse(text) }));
const stateOf = (app, sheetName) => indexRows(app, sheetName).find((r) => r.column === '').entries;
const pagesOf = (app, column, sheetName) => indexRows(app, sheetName).filter((r) => r.column === column);

/** fn の結果と、回ごとに読んだ範囲・書いた回数・スクリプトのロックを取った回数・console.warn */
function trace(app, fn) {
  const calls = app.sheetsApi.calls.length;
  const locks = app.lock.calls.length;
  const warns = [];
  const original = console.warn;
  console.warn = (...args) => { warns.push(args.join(' ')); };
  try {
    const result = fn();
    const used = app.sheetsApi.calls.slice(calls);
    return { result, warns, reads: plain(used.filter((x) => x.method === 'batchGet').map((x) => x.ranges)),
      writes: used.filter((x) => x.method !== 'batchGet').length, locks: app.lock.calls.slice(locks).filter((x) => x === 'tryLock').length };
  } finally {
    console.warn = original;
  }
}

test('定義の確かめ: indexes は { column } の並び。versioned の表だけ。キャッシュする表・無い列・真偽値の列・同じ列は Error。前の index は書き方を案内する', () => {
  const { c, gas } = boot({ prepare: false });
  const base = gas.get('SAMPLE_INDEXED_DB.tables.WORK_LOG');
  const open = (patch) => c.gssdbOpen_({ tables: { X: { ...base, ...patch } } }).X;
  assert.throws(() => open({ index: { column: 'start', key: String } }), /index は indexes に変わりました（indexes: \[\{ column: "start" \}\]/);
  for (const indexes of ['start', ['start'], [{ columns: ['start'] }], [{ column: 'start', key: String }], [null]]) {
    assert.throws(() => open({ indexes }), /indexes には、\{ column: 列の key \} を並べてください/);
  }
  assert.throws(() => open({ versioned: false }), /索引（indexes）は versioned の表だけ/);
  assert.throws(() => open({ cached: true }), /索引のある表はキャッシュできません/);
  assert.throws(() => open({ indexes: [{ column: 'nothing' }] }), /索引の列「nothing」がありません/);
  assert.throws(() => open({ indexes: [{ column: 'excluded' }] }), /索引の列「excluded」（型 boolean）は索引に使えません/);
  assert.throws(() => open({ indexes: [{ column: 'start' }, { column: 'start' }] }), /同じ列が 2 つあります/);
  assert.throws(() => open({ partition: { column: 'start', key: String }, indexes: [{ column: 'excluded' }] }), /索引に使えません/, '区画の表でも確かめる');
  assert.deepEqual(plain(open({}).indexes_.map((x) => x.key)), ['id', 'start', 'recorder'], 'ID の索引は、いつも付く');
  assert.equal(open({ indexes: [] }).indexes_.length, 0);
});

test('DB の準備: 索引の隠しシートを作り、全部の行（消した行も）から作り直す。何度実行してもよい。索引の無い定義では作らない', () => {
  const app = iboot();
  assert.equal(app.sheet('_gssdb_index').isSheetHidden(), true);
  assert.deepEqual(plain(app.sheet('_gssdb_index').dump()[0]), ['sheet_name', 'column', 'from', 'to', 'entries']);
  assert.ok(app.setupResults.includes('_gssdb_index: 作成'));
  assert.ok(app.setupResults.includes('_gssdb_index: work_logs の索引を作り直しました（0 行）'));
  assert.deepEqual(stateOf(app), { last_row: 1, last_id: '' });
  app.open().WORK_LOG.insertMany([entry(2), entry(1), entry(3, { start: null })], 'u');
  app.open().WORK_LOG.deleteById('w1');
  for (let i = 0; i < 2; i++) {
    const again = plain(app.c.gssdbPrepareDb_(app.def));
    assert.ok(again.includes('_gssdb_index: 作成済み'));
    assert.ok(again.includes('_gssdb_index: work_logs の索引を作り直しました（3 行）'));
    assert.deepEqual(stateOf(app), { last_row: 4, last_id: 'w3' });
    assert.deepEqual(pagesOf(app, 'start'), [{ column: 'start', from: '', to: '', entries: [[46024.375, 3, 'w1'], [46025.375, 2, 'w2']] }], '値の順。空の値は載せない');
    assert.deepEqual(pagesOf(app, 'id')[0].entries.map((e) => e[0]), ['w1', 'w2', 'w3']);
    assert.equal(indexRows(app).length, 4, '前の行が残らない');
  }
  assert.equal(boot().sheet('_gssdb_index'), null);
});

test('行を足す: 索引を書かず、ロックも取らない。足した行は、まだ索引に無い行として読める', () => {
  const app = iboot();
  const one = trace(app, () => app.open().WORK_LOG.insertMany(entries(0, 3), 'u'));
  assert.deepEqual([one.reads.length, one.writes, one.locks], [2, 1, 0], '案内がキャッシュに無いときだけ、読み込みが 1 回多い');
  assert.deepEqual(plain(one.result.map((r) => r._row)), [2, 3, 4]);
  const next = trace(app, () => app.open().WORK_LOG.insertMany(entries(3, 5), 'u'));
  assert.deepEqual([next.reads.length, next.writes, next.locks], [1, 1, 0]);
  assert.deepEqual(stateOf(app), { last_row: 1, last_id: '' });
  const t = app.open();
  t.WORK_LOG.readRange('start', { from: day(0) });
  const batch = trace(app, () => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry(5)] }], 'u'));
  assert.deepEqual([batch.reads.length, batch.writes, batch.locks], [0, 1, 0], '読んだあとの gssdbWriteBatch_ は書き込み 1 回だけ');
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('start', { from: day(2), to: day(5) })), ['w2', 'w3', 'w4']);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('recorder', 'r5')), ['w5']);
});

test('まだ索引に無い行が 100 行たまったら、足したあとに、ロックを取ってまとめて索引に入れる。ロックが取れなければ次に回す', () => {
  const app = iboot();
  app.open().WORK_LOG.insertMany(entries(0, 60), 'u');
  assert.deepEqual(stateOf(app), { last_row: 1, last_id: '' });
  app.lock.available = false;
  const busy = trace(app, () => app.open().WORK_LOG.insertMany(entries(60, 101), 'u'));
  assert.deepEqual([busy.result.length, busy.warns.length, stateOf(app).last_row], [41, 0, 1], '行は足せて、索引はそのまま');
  app.lock.available = true;
  const flushed = trace(app, () => app.open().WORK_LOG.insertMany([entry(101)], 'u'));
  assert.deepEqual([flushed.locks, flushed.writes], [1, 2]);
  assert.deepEqual(stateOf(app), { last_row: 103, last_id: 'w101' });
  assert.deepEqual(pagesOf(app, 'start').flatMap((p) => p.entries.map((e) => e[2])), entries(0, 102).map((r) => r.id));
  // 読んだ範囲で書く gssdbWriteBatch_・全部を読んでから書く gssdbWriteBatch_ でも入れる
  const range = app.open();
  range.WORK_LOG.readRange('start', { from: day(100) });
  app.c.gssdbWriteBatch_([{ table: range.WORK_LOG, inserts: entries(102, 202) }], 'u');
  assert.deepEqual(stateOf(app), { last_row: 203, last_id: 'w201' });
  const all = app.open();
  all.WORK_LOG.readAll();
  app.c.gssdbWriteBatch_([{ table: all.WORK_LOG, inserts: entries(202, 303) }], 'u');
  assert.deepEqual(stateOf(app), { last_row: 304, last_id: 'w302' });
  assert.equal(app.open().WORK_LOG.readBy('recorder', 'r1').length, 44);
});

test('まとめて索引に入れるとき: ID がばらばらの行（UUIDv4）が並ぶ表でも、gss-db が付けた ID の行は、ID の索引の 1 ページだけに入る', () => {
  const app = iboot();
  const v4 = (i) => createHash('sha256').update(String(i)).digest('hex')
    .replace(/^(.{8})(.{4}).(.{3}).(.{3})(.{12}).*$/, '$1-$2-4$3-8$4-$5');
  app.open().WORK_LOG.insertMany(entries(0, 600).map((r, i) => ({ ...r, id: v4(i) })), 'u');
  app.c.gssdbPrepareDb_(app.def);
  // モックの getUuid は番号の順に並ぶので、本物と同じく、ばらばらの v4 を返すようにする
  let made = 600;
  app.gas.get('Utilities').getUuid = () => v4(made++);
  const before = pagesOf(app, 'id');
  assert.ok(before.length >= 8, `${before.length} ページ`);
  const added = app.open().WORK_LOG.insertMany(entries(600, 700).map(({ id, ...rest }) => rest), 'u');
  assert.equal(stateOf(app).last_row, 701);
  const after = pagesOf(app, 'id');
  assert.equal(before.filter((p, i) => JSON.stringify(p) !== JSON.stringify(after[i])).length, 1, '書き換えたページ');
  assert.equal(after.length, before.length + 1, '長くなったページを分けた分');
  const read = app.open().WORK_LOG;
  assert.deepEqual([read.get(added[99].id).name, read.get(v4(0)).name], ['n699', 'n0'], '前の ID の行も、新しい ID の行も引ける');
});

/** 400 行を足して、DB の準備で索引を作った表に、まだ索引に無い行を 2 行足す（行は 2〜403 行目） */
function seeded(patch) {
  const app = iboot('SAMPLE_INDEXED_DB', patch);
  app.open().WORK_LOG.insertMany(entries(0, 400), 'u');
  app.c.gssdbPrepareDb_(app.def);
  app.open().WORK_LOG.insertMany(entries(400, 402), 'u');
  return app;
}

test('readRange（索引の列）: 案内がキャッシュにあれば 2 回。範囲の行と、索引に載せた最後の行から下だけを読む。古い範囲でも同じ', () => {
  const app = seeded();
  const t = app.open();
  const read = trace(app, () => t.WORK_LOG.readRange('start', { from: day(50), to: day(57), preload: [t.DAY_NOTE] }));
  assert.deepEqual(ids(read.result), entries(50, 57).map((r) => r.id));
  assert.equal(read.reads.length, 2);
  assert.ok(read.reads[0].includes("'work_logs'!1:1") && read.reads[0].includes("'day_notes'"), '見出しと preload の表は 1 回目');
  assert.deepEqual(read.reads[1], ["'work_logs'!A52:M59", "'work_logs'!A401:M"], '範囲の行（to も含む）と、最後の行から下');
  // 同じ・狭い範囲は読み直さない。広い範囲は読む
  assert.equal(trace(app, () => t.WORK_LOG.readRange('start', { from: day(51), to: day(53) })).reads.length, 0);
  assert.equal(trace(app, () => t.WORK_LOG.readRange('start', { from: day(49), to: day(53) })).reads.length, 2);
  // to だけ・まだ索引に無い行・何も無い範囲・時刻まで
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('start', { to: day(2) })), ['w0', 'w1']);
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('start', { from: day(399) })), ['w399', 'w400', 'w401']);
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('start', { from: day(1000) })), []);
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('start', { from: day(5, 9), to: day(6, 10) })), ['w5', 'w6']);
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('start', { from: day(5, 10), to: day(6, 9) })), []);
  // 案内がキャッシュに無ければ、もう 1 回（見出しと preload の表は、その回に読む）
  app.cache.store.clear();
  assert.deepEqual(trace(app, () => app.open().WORK_LOG.readRange('start', { from: day(50), to: day(57) })).reads.map((r) => r.length), [2, 2, 2]);
  // 範囲が無い・索引の無い列は、全部を 1 回で読む（あとの insertMany のために、最後の行の記録も同じ回で）
  for (const args of [['start', {}], ['name', { from: 'n5' }]]) {
    const { reads } = trace(app, () => app.open().WORK_LOG.readRange(...args));
    assert.deepEqual([reads.length, reads[0][0], reads[0].length], [1, "'work_logs'", 2]);
    assert.match(reads[0][1], /^'_gssdb_index'!A(\d+):E\1$/);
  }
});

test('readBy・gssdbLoad_（索引の列）: 当たった行だけを読む。ほかの条件は読んだ行を絞る。いくつの表でも 2 回', () => {
  const app = seeded();
  app.open().SUBTASK.insertMany(Array.from({ length: 50 }, (_, i) => ({ id: `s${i}`, taskId: `t${i % 25}`, name: `n${i % 2}` })), 'u');
  const both = app.open();
  const read = trace(app, () => app.c.gssdbLoad_([{ table: both.SUBTASK, by: { taskId: 't3' } }, { table: both.WORK_LOG, by: { recorder: 'r3', name: ['n3', 'n10', 'n4'] } }]));
  assert.deepEqual([read.reads.length, read.locks], [2, 0]);
  const after = trace(app, () => [both.SUBTASK.readBy('taskId', 't3'), both.WORK_LOG.readBy({ recorder: 'r3', name: ['n3', 'n10', 'n4'] })].map(ids));
  assert.deepEqual([after.reads.length, after.result], [0, [['s3', 's28'], ['w3', 'w10']]]);
  // 索引の無い条件（列だけを先に読む）と混ぜても、同じ回にまとまる
  const mixed = app.open();
  app.c.gssdbLoad_([], { headersOf: [mixed.WORK_LOG, mixed.SUBTASK] });
  assert.equal(trace(app, () => app.c.gssdbLoad_([{ table: mixed.SUBTASK, by: { taskId: 't3' } }, { table: mixed.WORK_LOG, by: { name: 'n20' } }])).reads.length, 2);
  assert.deepEqual(ids(mixed.WORK_LOG.readBy('name', 'n20')), ['w20']);
  // 値がいくつか・無い値・日時
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('start', [day(7), day(300), day(401)])), ['w7', 'w300', 'w401']);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('recorder', 'nobody')), []);
});

test('表の多くに当たる範囲は、索引を通さずに全部を読む', () => {
  const app = iboot();
  app.open().WORK_LOG.insertMany(entries(0, 3000), 'u');
  assert.ok(pagesOf(app, 'start').length > 4, 'ページが分かれる量');
  app.open().WORK_LOG.readBy('recorder', 'nobody');   // 案内をキャッシュに入れる
  const t = app.open();
  const wide = trace(app, () => t.WORK_LOG.readRange('start', { from: day(300) }));
  assert.deepEqual([wide.result.length, wide.reads.length, t.WORK_LOG.isLoaded_()], [2700, 1, true]);
  assert.equal(trace(app, () => t.WORK_LOG.readAll()).reads.length, 0);
  const narrow = trace(app, () => app.open().WORK_LOG.readRange('start', { from: day(2990) }));
  assert.deepEqual([ids(narrow.result).length, narrow.reads.length], [10, 2]);
});

test('ページは、長くなったら値の変わり目で分け、すき間なくつながる。同じ値だけで長いときは、その値だけのページに分ける', () => {
  const app = iboot();
  for (let i = 0; i < 2400; i += 120) {
    app.open().WORK_LOG.insertMany(entries(i, i + 120).map((r, k) => ({ ...r, recorder: (i + k) % 3 ? 'busy' : `r${k % 5}` })), 'u');
  }
  for (const column of ['id', 'start', 'recorder']) {
    const pages = app.gas.get('gssdb_sortPages_')(pagesOf(app, column).map((p) => ({ ...p, from: p.from === '' ? null : p.from, to: p.to === '' ? null : p.to })));
    assert.ok(pages.length > 3, column);
    assert.equal(pages[0].from, null);
    assert.equal(pages.at(-1).to, null);
    pages.forEach((p, i) => { if (i) assert.equal(p.from, pages[i - 1].to, column); });
    assert.ok(pages.every((p) => JSON.stringify(p.entries).length <= 10000), column);
    assert.equal(pages.reduce((n, p) => n + p.entries.length, 0), 2400, column);
  }
  assert.ok(pagesOf(app, 'recorder').some((p) => p.from === 'busy' && p.to === 'busy'));
  assert.equal(app.open().WORK_LOG.readBy('recorder', 'busy').length, 1600);
  assert.equal(app.open().WORK_LOG.readBy('recorder', 'r2').length, 160);
});

test('古い案内: ページが分かれたあとの古い案内がキャッシュに残っていても、読んだページの範囲で気づいて読み直す', () => {
  const app = iboot();
  app.open().WORK_LOG.insertMany(entries(0, 300), 'u');
  app.open().WORK_LOG.readBy('recorder', 'r1');
  const old = new Map(app.cache.store);
  for (let i = 300; i < 1200; i += 100) app.open().WORK_LOG.insertMany(entries(i, i + 100), 'u');
  const expected = ids(app.open().WORK_LOG.readRange('start', { from: day(900), to: day(910) }));
  old.forEach((v, k) => app.cache.store.set(k, v));
  const read = trace(app, () => app.open().WORK_LOG.readRange('start', { from: day(900), to: day(910) }));
  assert.deepEqual([ids(read.result), read.reads.length, read.warns.length], [expected, 4, 0], '古いページ・案内・ページ・行');
  assert.equal(trace(app, () => app.open().WORK_LOG.readRange('start', { from: day(900), to: day(910) })).reads.length, 2, '新しい案内がキャッシュに入る');
});

test('索引の列を変える更新: ロックの中で、行と索引を 1 回で書く。変えない更新・削除はロックを取らず、索引も書かない', () => {
  const app = seeded();
  const moved = trace(app, () => app.open().WORK_LOG.update('w10', { start: day(200, 8) }, { expectedVersion: 1, rowHint: 12 }));
  assert.deepEqual([moved.result.ok, moved.locks, moved.reads.length, moved.writes], [true, 1, 2, 1]);
  const read = (from, to) => ids(app.open().WORK_LOG.readRange('start', { from: day(from, 0), to: day(to, 0) }));
  assert.deepEqual([read(199, 201), read(9, 12)], [['w199', 'w10', 'w200'], ['w9', 'w11']]);
  // 元の値に戻す: 前の項目が残っているので、二重に足さない
  app.open().WORK_LOG.update('w10', { start: day(10) }, { rowHint: 12 });
  assert.deepEqual([read(199, 201), read(9, 12)], [['w199', 'w200'], ['w9', 'w10', 'w11']]);
  assert.equal(pagesOf(app, 'start').flatMap((p) => p.entries).filter((e) => e[1] === 12).length, 2);
  // 索引の列を変えない更新・削除
  const index = indexRows(app);
  const same = trace(app, () => app.open().WORK_LOG.update('w20', { name: 'x' }, { rowHint: 22 }));
  assert.deepEqual([same.locks, same.reads.length, same.writes], [0, 1, 1]);
  const del = trace(app, () => app.open().WORK_LOG.deleteById('w21', { rowHint: 23 }));
  assert.deepEqual([del.locks, del.reads.length, del.writes], [0, 1, 1]);
  assert.deepEqual(indexRows(app), index);
  assert.deepEqual(read(19, 23), ['w19', 'w20', 'w22'], '消した行は出てこない');
  // まだ索引に無い行: ロックは取るが、索引は書かない
  assert.equal(trace(app, () => app.open().WORK_LOG.update('w401', { start: day(5, 7) })).locks, 1);
  assert.deepEqual([indexRows(app), read(5, 6)], [index, ['w401', 'w5']]);
  // updateMany・gssdbWriteBatch_
  const many = trace(app, () => app.open().WORK_LOG.updateMany([{ id: 'w30', changes: { recorder: 'z' }, rowHint: 32 }, { id: 'w31', changes: { name: 'y' }, rowHint: 33 }]));
  assert.deepEqual([many.locks, many.reads.length, many.writes], [1, 2, 1]);
  const t = app.open();
  t.WORK_LOG.readRange('start', { from: day(40), to: day(42) });
  const batch = trace(app, () => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, updates: [{ id: 'w40', changes: { recorder: 'z' }, expectedVersion: 1 }], inserts: [entry(500, { recorder: 'z' })] }], 'u'));
  assert.deepEqual([batch.result.ok, batch.locks, batch.reads.length, batch.writes], [true, 1, 1, 1]);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('recorder', 'z')), ['w30', 'w40', 'w500']);
});

test('関数の changes・onUpdate が索引の列を変えるときは、書く前に分かったところで、ロックの中で始めからやり直す', () => {
  const app = seeded((def) => ({ ...def, tables: { ...def.tables,
    WORK_LOG: { ...def.tables.WORK_LOG, onUpdate: (next, current) => (next.name === 'hook' ? { recorder: 'hooked' } : {}) } } }));
  let called = 0;
  const fn = trace(app, () => app.open().WORK_LOG.update('w10', (current) => { called++; return { start: new Date(current.start.getTime() + 86400000 * 100) }; }, { rowHint: 12 }));
  assert.deepEqual([fn.result.ok, fn.locks, fn.writes, called, fn.result.record.version], [true, 1, 1, 2, 2]);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('start', day(110))), ['w10', 'w110']);
  const plainFn = trace(app, () => app.open().WORK_LOG.update('w11', () => ({ name: 'x' }), { rowHint: 13 }));
  assert.deepEqual([plainFn.locks, plainFn.writes], [0, 1]);
  assert.equal(trace(app, () => app.open().WORK_LOG.updateMany([{ id: 'w12', changes: { name: 'hook' } }])).locks, 1);
  const t = app.open();
  t.WORK_LOG.readBy('recorder', 'r6');
  assert.equal(trace(app, () => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, updates: [{ id: 'w13', changes: { name: 'hook' } }] }], 'u')).locks, 1);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('recorder', 'hooked')), ['w12', 'w13']);
});

test('ロックが取れなければ、索引の列を変える更新は GssdbError（何も書かない）', () => {
  const app = seeded();
  app.lock.available = false;
  const failed = trace(app, () => assert.throws(() => app.open().WORK_LOG.update('w10', { start: day(0) }), (e) => e.name === 'GssdbError'));
  assert.equal(failed.writes, 0);
  assert.equal(app.open().WORK_LOG.update('w10', { name: 'x' }).ok, true);
});

test('gssdbWriteBatch_: 読んでいない行だけを索引で読んで版を比べる（全部は読まない）。すでにある ID（消した行も）は Error', () => {
  const app = seeded();
  const t = app.open();
  const upd = trace(app, () => app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, updates: [{ id: 'w5', changes: { name: 'x' }, expectedVersion: 1 }] }], 'u'));
  assert.deepEqual([upd.result.ok, upd.reads.length, upd.writes], [true, 2, 1]);
  assert.ok(!upd.reads.flat().includes("'work_logs'"));
  const conflict = app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG, updates: [{ id: 'w5', changes: { name: 'y' }, expectedVersion: 1 }] }], 'u');
  assert.deepEqual([conflict.ok, conflict.record.name], [false, 'x']);
  app.open().WORK_LOG.deleteById('w6');
  for (const id of ['w5', 'w6', 'w401']) {
    assert.throws(() => app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG, inserts: [entry(0, { id })] }], 'u'), /すでにあります/, id);
  }
  assert.throws(() => app.c.gssdbWriteBatch_([{ table: app.open().WORK_LOG, updates: [{ id: 'none', changes: { name: 'x' } }] }], 'u'),
    (e) => e.name === 'GssdbError' && /対象の行が見つかりません/.test(e.message));
});

/** シートのデータの行を、人が書き換えたように並べ直す（見出しはそのまま） */
function rewriteRows(sheet, edit) {
  const [header, ...rows] = sheet.dump();
  sheet.clear();
  sheet.setRows([header, ...edit(rows)]);
}

test('索引が合わないとき（人が行を消した・入れた・並べ替えた・下を消した）: console.warn を出して全部を読み、欠けない。索引の作り直しで直る', () => {
  const edits = {
    消した: (app) => app.sheet('work_logs').deleteRow(3),
    入れた: (app) => rewriteRows(app.sheet('work_logs'), (rows) => [rows[0], ['h', 'human', 'h', '', '', false], ...rows.slice(1)]),
    並べ替えた: (app) => rewriteRows(app.sheet('work_logs'), (rows) => [...rows].reverse()),
    下を消した: (app) => app.sheet('work_logs').deleteRows(300, 701),
  };
  for (const [name, edit] of Object.entries(edits)) {
    const app = seeded();
    edit(app);
    const all = app.open().WORK_LOG.readAll();
    const read = trace(app, () => app.open().WORK_LOG.readRange('start', { from: day(100), to: day(103) }));
    assert.deepEqual([ids(read.result), read.warns.length], [['w100', 'w101', 'w102'], 1], name);
    assert.match(read.warns[0], /表「work_logs」の索引が、今のシートと合いません.*索引の作り直し（gssdbRebuildIndexes_）を実行してください/);
    assert.deepEqual(ids(app.open().WORK_LOG.readBy('recorder', 'r2')), ids(all.filter((r) => r.recorder === 'r2')), name);
    assert.equal(app.open().WORK_LOG.get('w100').id, 'w100', name);
    assert.equal(app.open().WORK_LOG.update('w100', { start: day(100, 5) }).ok, true, name);
    app.c.gssdbRebuildIndexes_(app.def);
    const fixed = trace(app, () => app.open().WORK_LOG.readRange('start', { from: day(100, 0), to: day(103) }));
    assert.deepEqual([ids(fixed.result), fixed.warns.length], [['w100', 'w101', 'w102'], 0], name);
  }
});

test('人が途中の行の中身を消し、そこに insertMany の行が入っても、索引に入れるので見つかる', () => {
  const app = seeded();
  // モックの append は最後の行の次に書くので、本物の Values.append と同じく、途中の空の行に書かせる
  const sheet = app.sheet('work_logs');
  const { Values } = app.c.Sheets.Spreadsheets;
  const original = Values.append;
  Values.append = (resource, id, range) => {
    resource.values[0].forEach((v, c) => sheet.setCell(50, c + 1, v));
    return { updates: { updatedRange: `${range.replace(/!.*$/, '')}!A50:M50` } };
  };
  // 何も読まずに・見出しだけを先に読んで・全部を先に読んで足す
  const loads = [() => {}, (t) => app.c.gssdbLoad_([], { headersOf: [t.WORK_LOG] }), (t) => t.WORK_LOG.readAll()];
  loads.forEach((load, i) => {
    for (let c = 1; c <= 13; c++) sheet.setCell(50, c, '');
    const id = `w${900 + i}`;
    const t = app.open();
    load(t);
    const added = trace(app, () => t.WORK_LOG.insertMany([entry(900 + i)], 'u'));
    assert.deepEqual([added.result[0]._row, added.locks, added.warns.length], [50, 1, 0]);
    assert.deepEqual(ids(app.open().WORK_LOG.readBy('start', day(900 + i))), [id]);
    assert.equal(app.open().WORK_LOG.get(id)._row, 50);
  });
  Values.append = original;
});

test('先に見出し・全部を読んだ表への insertMany: 記録も先の回で読むので、読み込みは 0 回。先に読む回数も増えない', () => {
  for (const name of ['SAMPLE_INDEXED_DB', 'SAMPLE_PARTITIONED_INDEXED_DB']) {
    const app = iboot(name);
    app.open().WORK_LOG.insertMany(entries(0, 5), 'u');
    app.c.gssdbPrepareDb_(app.def);
    app.open().WORK_LOG.readBy('recorder', 'r1');   // 案内（と区画の目録）をキャッシュに入れる
    app.open().SUBTASK.readBy('taskId', 't1');
    const loads = [
      [1, (t) => app.c.gssdbLoad_([], { headersOf: [t.WORK_LOG] })],
      [1, (t) => app.c.gssdbLoad_([t.WORK_LOG])],
      [1, (t) => t.WORK_LOG.readAll()],
      [null, (t) => t.SUBTASK.readRange('taskId', { from: 'a', preload: [t.WORK_LOG] })],
      [null, (t) => app.c.gssdbLoad_([{ table: t.SUBTASK, by: { taskId: 't1' } }], { headersOf: [t.WORK_LOG] })],
    ];
    loads.forEach(([reads, load], i) => {
      const t = app.open();
      const first = trace(app, () => load(t));
      // SUBTASK を読む回数は、その索引の有無で違うので、ここでは比べない
      if (reads !== null) assert.equal(first.reads.length, reads, `${name} ${i}`);
      const added = trace(app, () => t.WORK_LOG.insertMany([entry(10 + i)], 'u'));
      assert.deepEqual([added.reads.length, added.writes, added.locks, added.warns.length], [0, 1, 0, 0], `${name} ${i}`);
      assert.deepEqual(ids(app.open().WORK_LOG.readBy('start', day(10 + i))), [`w${10 + i}`]);
    });
  }
});

test('案内がキャッシュに無いとき: 先に読む回で案内も読み、insertMany の読み込みは記録の 1 回だけ', () => {
  const app = seeded();
  const loads = [(t) => app.c.gssdbLoad_([], { headersOf: [t.WORK_LOG] }), (t) => t.WORK_LOG.readAll()];
  loads.forEach((load, i) => {
    app.cache.store.clear();
    for (const [k, expected] of [[0, 1], [1, 0]]) {
      const t = app.open();
      assert.equal(trace(app, () => load(t)).reads.length, 1);
      assert.equal(trace(app, () => t.WORK_LOG.insertMany([entry(500 + i * 2 + k)], 'u')).reads.length, expected);
    }
  });
});

test('先に読んだ記録でも、100 行たまればまとめて索引に入れる', () => {
  const app = seeded();
  const t = app.open();
  app.c.gssdbLoad_([], { headersOf: [t.WORK_LOG] });
  t.WORK_LOG.insertMany(entries(402, 450), 'u');
  assert.equal(stateOf(app).last_row, 401);
  t.WORK_LOG.insertMany(entries(450, 510), 'u');
  assert.deepEqual(stateOf(app), { last_row: 511, last_id: 'w509' });
});

test('案内が古い・索引のシートが無いときも、見出し・全部を読む処理は止まらない（記録を除いて読み直す）', () => {
  const app = seeded();
  app.open().WORK_LOG.readBy('recorder', 'r1');
  const key = [...app.cache.store.keys()].find((k) => k.endsWith(':work_logs'));
  const guide = app.cache.store.get(key);
  const loads = [(t) => app.c.gssdbLoad_([], { headersOf: [t.WORK_LOG] }), (t) => t.WORK_LOG.readAll()];
  loads.forEach((load, i) => {
    app.cache.store.set(key, JSON.stringify([99999, []]));   // 索引のシートの行数より下
    const t = app.open();
    assert.equal(trace(app, () => load(t)).reads.length, 2, '失敗した 1 回と、やり直し');
    assert.equal(t.WORK_LOG.insertMany([entry(600 + i)], 'u').length, 1);
  });
  app.active.deleteSheet(app.sheet('_gssdb_index'));
  for (const load of loads) {
    app.cache.store.set(key, guide);
    load(app.open());
    app.cache.store.delete(key);
    assert.equal(trace(app, () => load(app.open())).reads.length, 1);
  }
  assert.equal(app.open().WORK_LOG.readAll().length, 404);
});

test('区画が多いとき: 一緒に読む記録は、長さの目安に収まる分だけを、後ろの区画から入れる', () => {
  const app = iboot('SAMPLE_PARTITIONED_INDEXED_DB');
  const years = Array.from({ length: 90 }, (_, i) => 2000 + i);
  app.open().WORK_LOG.insertMany(years.map((y) => entry(y, { start: new Date(y, 5, 1) })), 'u');
  app.open().WORK_LOG.readBy('recorder', 'r1');
  const t = app.open();
  const [ranges] = trace(app, () => app.c.gssdbLoad_([], { headersOf: [t.WORK_LOG] })).reads;
  const states = ranges.filter((r) => r.startsWith("'_gssdb_index'"));
  assert.ok(states.length > 0 && states.length < 90,String(states.length));
  assert.ok(states.map((r) => `&ranges=${encodeURIComponent(r)}`).join('').length <= app.gas.get('GSSDB_SCAN_QUERY_LENGTH'));
  assert.equal(trace(app, () => t.WORK_LOG.insertMany([entry(1, { start: new Date(2089, 6, 1) })], 'u')).reads.length, 0);
  assert.equal(trace(app, () => t.WORK_LOG.insertMany([entry(2, { start: new Date(2000, 6, 1) })], 'u')).reads.length, 1);
});

test('索引がまだ使えないとき（前の版の形の索引・DB の準備をしていない列・壊れたページ）: 全部を読む。書き込みはできる', () => {
  const breaks = {
    前の版の形: (app) => {
      const sheet = app.sheet('_gssdb_index');
      sheet.clear();
      sheet.setRows([['sheet_name', 'key', 'row', 'id'], ['work_logs', '2026-01', 2, 'w0'], ['work_logs', '2026-02', 33, 'w31']]);
      app.cache.store.clear();
    },
    列の索引が無い: (app) => {
      const sheet = app.sheet('_gssdb_index');
      sheet.dump().forEach((r, i) => { if (r[1] === 'start') for (let c = 1; c <= 5; c++) sheet.setCell(i + 1, c, ''); });
    },
    壊れたページ: (app) => {
      const sheet = app.sheet('_gssdb_index');
      sheet.dump().forEach((r, i) => { if (r[1] === 'start') sheet.setCell(i + 1, 5, '[[1,'); });
    },
  };
  for (const [name, edit] of Object.entries(breaks)) {
    const app = seeded();
    edit(app);
    const read = () => trace(app, () => ids(app.open().WORK_LOG.readRange('start', { from: day(100, 0), to: day(102, 0) })));
    const first = read();
    assert.deepEqual([first.result, first.warns.length], [['w100', 'w101'], 1], name);
    app.open().WORK_LOG.insertMany(entries(402, 520), 'u');
    assert.equal(trace(app, () => app.open().WORK_LOG.update('w7', { start: day(100, 3) })).result.ok, true, name);
    assert.deepEqual(read().result, ['w7', 'w100', 'w101'], name);
    app.c.gssdbPrepareDb_(app.def);
    const fixed = read();
    assert.deepEqual([fixed.result, fixed.warns.length], [['w7', 'w100', 'w101'], 0], name);
  }
});

test('区画の表: 書くときに作った区画にも、空の索引ができる（DB の準備をしなくても、索引で読める）', () => {
  const app = iboot('SAMPLE_PARTITIONED_INDEXED_DB');
  const read = trace(app, () => {
    app.open().WORK_LOG.insertMany([entry(1), entry(400)], 'u');
    app.open().WORK_LOG.update('w1', { start: day(800) });
    return ids(app.open().WORK_LOG.readBy('recorder', 'r1'));
  });
  assert.deepEqual([read.result, read.warns], [['w400', 'w1'].filter((id) => id !== 'w400' || 400 % 7 === 1), []]);
  for (const year of [2026, 2027, 2028]) assert.deepEqual(stateOf(app, `work_logs_${year}`), { last_row: 1, last_id: '' });
});

test('索引のシートが無ければ GssdbError（DB の準備を案内する）', () => {
  const app = seeded();
  app.active.deleteSheet(app.sheet('_gssdb_index'));
  for (const fn of [(w) => w.readRange('start', { from: day(1) }), (w) => w.readBy('recorder', 'r1'), (w) => w.insertMany([entry(1000)], 'u')]) {
    assert.throws(() => fn(app.open().WORK_LOG), (e) => e.name === 'GssdbError' && /索引のシート「_gssdb_index」がありません。DB の準備/.test(e.message));
  }
});

test('replaceAll: 書いた行から、この表の索引だけを作り直す（ほかの表の索引は残す）', () => {
  const app = seeded();
  const others = indexRows(app, 'subtasks');
  app.open().WORK_LOG.replaceAll([entry(3), entry(1), entry(2, { deleted: true })], 'migrator');
  assert.deepEqual(stateOf(app), { last_row: 4, last_id: 'w2' });
  assert.deepEqual(pagesOf(app, 'id').flatMap((p) => p.entries), [['w1', 3, 'w1'], ['w2', 4, 'w2'], ['w3', 2, 'w3']]);
  assert.deepEqual(indexRows(app, 'subtasks'), others);
  const read = trace(app, () => app.open().WORK_LOG.readRange('start', { from: day(0) }));
  assert.deepEqual([ids(read.result), read.warns.length], [['w1', 'w3'], 0]);
});

test('案内は詰めてキャッシュに入れ、元に戻せる。UUID の 30,000 行の表（索引 3 つ）でも、キャッシュの 1 件の上限に収まる', () => {
  const app = iboot();
  const [pack, unpack] = ['gssdb_packGuide_', 'gssdb_unpackGuide_'].map((name) => app.gas.get(name));
  const page = (row, from, to) => ({ row, from, to });
  for (const guide of [
    { stateRow: 9, columns: { id: [page(2, null, null)], start: [] } },
    { stateRow: 9, columns: { start: [page(2, null, 5), page(7, 5, 5), page(4, 5, 8.5), page(3, 8.5, null)] } },
    { stateRow: 9, columns: { name: [page(2, null, 'b'), page(3, 'c', 'd'), page(4, null, '')] } },   // つながっていない（人が直した）
  ]) assert.deepEqual(plain(unpack(pack(guide))), guide);
  for (const text of [undefined, '', '{', 'null', '{"stateRow":2,"columns":{}}']) assert.equal(unpack(text), null);

  const uuid = (i) => `${String(i).padStart(8, '0')}-0000-4000-8000-000000000000`;
  const pages = Array.from({ length: 400 }, (_, i) => page(1000 + i, i ? uuid(i) : null, i < 399 ? uuid(i + 1) : null));
  const large = { stateRow: 2, columns: { id: pages, parent_id: pages, start: pages } };
  assert.ok(JSON.stringify(large).length > 100 * 1024);
  assert.ok(pack(large).length < 60 * 1024);
});

test('案内をキャッシュに置かない（cache.enabled が false・CacheService の失敗）ときも、結果は同じ', () => {
  const app = seeded();
  app.scriptProperties.SAMPLE_CACHE = 'off';
  app.cache.store.clear();
  const off = trace(app, () => app.open().WORK_LOG.readBy('start', day(9)));
  assert.deepEqual([ids(off.result), off.reads.length, app.cache.store.size], [['w9'], 3, 0]);
  delete app.scriptProperties.SAMPLE_CACHE;
  app.cache.fail = true;
  assert.deepEqual(trace(app, () => ids(app.open().WORK_LOG.readBy('start', day(9)))).result, ['w9']);
});

test('数値の ID・数値の列・混ざった文字の値でも引ける', () => {
  const app = iboot('SAMPLE_DB', (def) => ({ ...def, tables: { ...def.tables, WORK_LOG: { ...def.tables.WORK_LOG,
    system: { id: { generate: 'sequential' } }, indexes: [{ column: 'importedRow' }, { column: 'name' }] } } }));
  app.open().WORK_LOG.insertMany(Array.from({ length: 150 }, (_, i) => ({ name: i % 2 ? `${i}` : `x${i}`, importedRow: i / 3 })), 'u');
  assert.equal(stateOf(app).last_row, 151);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('importedRow', 7 / 3)), [8]);
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('importedRow', { from: 1, to: 2 })), [4, 5, 6]);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('name', ['7', 'x8'])), [8, 9]);
  assert.deepEqual(ids(app.open().WORK_LOG.readRange('id', { from: 149 })), [149, 150]);
  assert.equal(app.open().WORK_LOG.get('77')._row, 78);
});

/** 種を決めた乱数（0 以上 n 未満の整数） */
function randomOf(seed) {
  let s = seed;
  return (n) => {
    s = (s * 1103515245 + 12345) % 2147483648;
    return Math.floor((s / 2147483648) * n);
  };
}

test('索引の無い形と結果が同じ: ランダムな順の足す・直す・移す・消す・まとめて書くのあとも、どの読み方でも同じ', () => {
  const run = (name, seed) => {
    const app = iboot(name);
    const rnd = randomOf(seed);
    const out = [];
    const live = [];
    let next = 0;
    const make = () => {
      const i = next++;
      live.push(`w${i}`);
      return entry(i, { start: rnd(20) ? day(rnd(900)) : day(400), recorder: `r${rnd(12)}` });
    };
    const pick = () => live[rnd(live.length)];
    const byId = (records) => strip(records).sort((a, b) => (a.id < b.id ? -1 : 1));
    app.open().WORK_LOG.insertMany(Array.from({ length: 700 }, make), 'u');
    for (let step = 0; step < 60; step++) {
      const w = app.open().WORK_LOG;
      const op = rnd(7);
      if (op === 0) w.insertMany(Array.from({ length: 1 + rnd(60) }, make), 'u');
      if (op === 1) w.update(pick(), { start: day(rnd(900)) }, { user: 'u' });
      if (op === 2) w.update(pick(), { name: `x${step}` }, { user: 'u' });
      if (op === 3) w.updateMany([...new Set([pick(), pick(), pick()])].map((id) => ({ id, changes: { recorder: `r${rnd(12)}`, start: day(rnd(900)) } })), 'u');
      if (op === 4) w.deleteById(live.splice(rnd(live.length), 1)[0], { user: 'u' });
      if (op === 5) {
        const from = rnd(900);
        const target = w.readRange('start', { from: day(from), to: day(from + 30) });
        const updates = target.slice(0, 2).map((r, i) => ({ id: r.id, changes: { start: day((from + 37 * i) % 900) }, expectedVersion: r.version }));
        assert.equal(app.c.gssdbWriteBatch_([{ table: w, updates, inserts: [make(), make()] }], 'u').ok, true);
      }
      if (op === 6 && rnd(4) === 0) app.c.gssdbPrepareDb_(app.def);
      const from = rnd(900);
      out.push(strip(app.open().WORK_LOG.readRange('start', { from: day(from), to: day(from + rnd(60)) })).sort((a, b) => (a.start < b.start ? -1 : a.start > b.start ? 1 : a.id < b.id ? -1 : 1)));
      out.push(byId(app.open().WORK_LOG.readBy('recorder', `r${rnd(13)}`)));
      out.push(byId(app.open().WORK_LOG.readBy({ start: day(400), recorder: [`r${rnd(12)}`, `r${rnd(12)}`] })));
      out.push(strip([app.open().WORK_LOG.get(pick()), app.open().WORK_LOG.get(`w${rnd(next)}`)].filter(Boolean)));
    }
    out.push(byId(app.open().WORK_LOG.readAll()));
    return out;
  };
  for (const seed of [1, 20, 300]) {
    const expected = run('SAMPLE_DB', seed);
    for (const name of ['SAMPLE_INDEXED_DB', 'SAMPLE_PARTITIONED_INDEXED_DB']) {
      const warned = [];
      const original = console.warn;
      console.warn = (m) => warned.push(m);
      try {
        const got = run(name, seed);
        got.forEach((x, i) => assert.deepEqual(x, expected[i], `${name} seed ${seed} #${i}`));
      } finally {
        console.warn = original;
      }
      assert.deepEqual(warned, [], '索引は最後まで合っている');
    }
  }
});
