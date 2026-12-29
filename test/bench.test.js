/**
 * 計測の関数（bench/benchShapes.js）: 件数を小さくして、モックの上で benchPrepare → benchRun → benchCleanup を流す。
 * 本物の GAS での速さは測れないので、続きから進むこと・4 つの形の中身と結果が同じこと・結果のシートの形を確かめる。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { createGasMocks, loadGas, plain } = require('../testing');
const { ROOT } = require('./helpers/boot');

// budgetMs が 0 だと、テストの間にパソコンの時計が戻ったとき、1 回の実行で 2 つ以上進んで回数が合わなくなる
const SMALL = { totalRows: 1200, months: 30, people: 3, batchRows: 200, repeat: 2, budgetMs: -3600 * 1000 };

function bootBench() {
  const mocks = createGasMocks();
  const trashed = [];
  const DriveApp = { getFileById: (id) => ({ setTrashed: (v) => { if (v) trashed.push(id); } }) };
  const gas = loadGas({ ...mocks.globals, DriveApp }, { root: ROOT, extraFiles: [path.join(ROOT, 'bench', 'benchShapes.js')] });
  const c = gas.context;
  const state = () => JSON.parse(mocks.scriptProperties.GSSDB_BENCH_STATE || 'null');
  const ss = (id) => mocks.created.find((s) => s.id === id);
  return { ...mocks, gas, c, trashed, state, ss };
}

/** 終わるまで fn を呼ぶ（budgetMs が負なので、1 回の実行で 1 つずつ進む） */
function untilDone(fn, isDone) {
  let calls = 0;
  for (; calls < 1000 && !isDone(); calls++) fn();
  return calls;
}

test('benchPrepare: 形ごとのスプレッドシートを作り、時間で止まっても続きから、同じ行を入れる', () => {
  const app = bootBench();
  const first = plain(app.c.benchPrepare(SMALL));
  assert.equal(first[0], 'スプレッドシートを作りました。');
  assert.ok(first.at(-1).startsWith('まだ途中です'));
  assert.deepEqual(app.created.map((s) => s.name), ['gss-db 計測（どれも無い）', 'gss-db 計測（区画だけ）', 'gss-db 計測（索引だけ）',
    'gss-db 計測（区画と索引）', 'gss-db 計測の結果']);
  assert.equal(app.state().inserted.plain, 200, '1 回の実行で 1 つ（budgetMs が負）');
  assert.ok(plain(app.c.benchPrepare({ totalRows: 1 }))[0].startsWith('準備の途中なので、引数は使わず'));
  const calls = untilDone(() => app.c.benchPrepare(), () => Object.values(app.state().inserted).every((n) => n === 1200));
  assert.equal(calls, 23, '残りの 23 回（4 つの形 × 6 回 − 2 回 ＋ 索引だけの形の索引の作り直し 1 回）');
  assert.equal(app.c.benchPrepared_(app.state()), false, '区画と索引の形の索引をまだ作り直していない');
  assert.ok(plain(app.c.benchPrepare()).at(-1).startsWith('準備ができました'));
  assert.deepEqual(plain(app.state().indexed), { index: true, both: true });
  // 4 つの形の中身が同じ
  const s = app.state();
  const read = (shape) => plain(app.c.gssdbOpen_(app.c.benchDefOf_(shape), app.ss(s.spreadsheets[shape])).LOG.readAll()
    .map(({ _row, _partition, updatedAt, ...r }) => r).sort((a, b) => (a.id < b.id ? -1 : 1)));
  const rows = read('plain');
  assert.equal(rows.length, 1200);
  assert.deepEqual(rows.map((r) => r.id).slice(0, 2), ['bench-0000000', 'bench-0000001']);
  for (const shape of ['partition', 'index', 'both']) assert.deepEqual(read(shape), rows, shape);
  // 開始は足した順に並び、作成日時はその日の 18 時
  assert.ok(rows.every((r, i) => i === 0 || new Date(r.start) >= new Date(rows[i - 1].start)));
  assert.ok(rows.every((r) => new Date(r.createdAt).getHours() === 18));
  // 区画の形は年ごとのシート、索引の形は索引の行がある
  assert.ok(app.ss(s.spreadsheets.partition).getSheets().some((sh) => /^records_\d{4}$/.test(sh.getName())));
  assert.ok(app.ss(s.spreadsheets.both).getSheetByName('_gssdb_index').dump().length > 3);
  // 索引は作り直してあり、全部の行が入っている
  const index = app.ss(s.spreadsheets.index).getSheetByName('_gssdb_index').dump();
  assert.equal(JSON.parse(index.find((r) => r[0] === 'records' && r[1] === '')[4]).last_row, 1201);
  assert.equal(index.filter((r) => r[1] === 'start').reduce((n, r) => n + JSON.parse(r[4]).length, 0), 1200);
});

test('benchRun: 4 つの形 × 8 つの操作 × repeat 回を、続きから測って結果のシートに書き、まとめを作る。benchCleanup は形のスプレッドシートを捨てる', () => {
  const app = bootBench();
  untilDone(() => app.c.benchPrepare(SMALL), () => (app.state() ? app.c.benchPrepared_(app.state()) : false));
  const total = 4 * 8 * 2;
  const calls = untilDone(() => app.c.benchRun(), () => app.state().run && app.state().run.next >= total);
  assert.equal(calls, total);
  const result = app.ss(app.state().resultId);
  const [header, ...rows] = result.getSheetByName('結果').dump();
  assert.deepEqual(header.slice(0, 6), ['計測', '日時', '形', '操作', '回', '全体 ms']);
  assert.equal(rows.length, total);
  assert.ok(rows.every((r) => r[0] === '第 1 回'));
  // 返した行は、形によらず同じ（同じ行・同じ操作なので）
  const col = (name) => header.indexOf(name);
  const returned = {};
  for (const r of rows) {
    const k = `${r[col('操作')]}/${r[col('回')]}`;
    (returned[k] = returned[k] || []).push(r[col('返した行')]);
  }
  for (const [k, values] of Object.entries(returned)) assert.equal(new Set(values).size, 1, `${k}: ${values}`);
  assert.ok(returned['最近 1 週間を読む/1'][0] > 0);
  assert.ok(rows.every((r) => r[col('読みの回数')] >= 1 && r[col('全体 ms')] >= 0));
  // 読む行は、索引・区画で減る
  const readRows = (shape, op) => rows.find((r) => r[col('形')] === shape && r[col('操作')] === op)[col('読んだ行')];
  assert.ok(readRows('索引だけ', '最近 1 週間を読む') < readRows('どれも無い', '最近 1 週間を読む'));
  assert.ok(readRows('区画と索引', '最近 1 週間を読む') < readRows('区画だけ', '最近 1 週間を読む'));
  const summary = result.getSheetByName('まとめ').dump();
  assert.deepEqual(summary[1], ['全体 ms（中央値）', 'どれも無い', '区画だけ', '索引だけ', '区画と索引']);
  assert.equal(summary.length, 1 + 9 + 1 + 9);
  // 終わったあとに実行すると、新しく測り直す
  app.c.benchRun({ repeat: 1 });
  assert.equal(app.state().run.name, '第 2 回');
  // 片づけ
  const ids = Object.values(app.state().spreadsheets);
  const lines = plain(app.c.benchCleanup());
  assert.deepEqual(app.trashed, ids);
  assert.equal(app.state(), null);
  assert.ok(lines[1].includes(result.getUrl()));
  assert.deepEqual(plain(app.c.benchCleanup()), ['片づけるものはありません。']);
});

test('benchRun: benchPrepare が終わっていなければ Error', () => {
  const app = bootBench();
  assert.throws(() => app.c.benchRun(), /先に benchPrepare を、最後まで実行してください/);
  app.c.benchPrepare(SMALL);
  assert.throws(() => app.c.benchRun(), /先に benchPrepare を/);
});
