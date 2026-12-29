/**
 * 速さ: Sheets API の呼び出しの回数（GAS ではこの呼び出し 1 回ごとに 0.1〜0.5 秒かかるので、回数がそのまま待ち時間になる）。
 * 表の読み書きはすべて Sheets API（読み込みは batchGet、追加は append、更新は update・Values.batchUpdate）で、getRange は使わない。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

function setup() {
  const app = boot();
  const { t } = app;
  t.PERSON.insertMany([{ person: '山田', active: true, sortOrder: 1 }, { person: '佐藤', active: true, sortOrder: 2 }]);
  const tasks = Array.from({ length: 20 }, (_, i) => ({ id: `t${i}`, title: `タスク${i}`, sortOrder: i }));
  t.TASK.insertMany(tasks);
  t.SUBTASK.insertMany(tasks.flatMap((x) => [1, 2, 3].map((n) => ({ taskId: x.id, name: `サブタスク${n}`, sortOrder: n }))));
  return { ...app, subtasks: () => app.fresh().SUBTASK.readAll() };
}

test('まとめて読む（gssdbLoad_）: 複数の表を 1 回のリクエストで読み、そのあとの readAll・get は読まない。headersOf の表は見出しだけを同じリクエストで読む', () => {
  const { c, fresh, count, sheetsApi } = setup();
  const t = fresh();
  const { batchGets, ranges } = count(() => c.gssdbLoad_([t.TASK, t.SUBTASK], { headersOf: [t.WORK_LOG] }));
  assert.deepEqual({ batchGets, ranges }, { batchGets: 1, ranges: 0 });
  assert.deepEqual(plain(sheetsApi.calls[0].ranges), ["'tasks'", "'subtasks'", "'work_logs'!1:1"]);
  assert.deepEqual([sheetsApi.calls[0].valueRenderOption, sheetsApi.calls[0].dateTimeRenderOption], ['UNFORMATTED_VALUE', 'SERIAL_NUMBER']);
  const after = count(() => [t.TASK.readAll().length, t.SUBTASK.get('t0') === null, t.TASK.get('t1').title]);
  assert.deepEqual(plain(after.result), [20, true, 'タスク1']);
  assert.equal(after.batchGets, 0);
  assert.equal(count(() => c.gssdbLoad_([t.TASK])).batchGets, 0, '読んだ表は読み直さない');
});

test('追加: シートを全体は読まず、見出しを読んで append 1 回で書く。書いた行番号（append の応答）をレコードに入れて返す', () => {
  const { fresh, count, sheetsApi } = setup();
  const t = fresh();
  const { result, batchGets, appends } = count(() => t.SUBTASK.insertMany([{ taskId: 't1', name: 'a' }, { taskId: 't1', name: 'b' }]));
  assert.deepEqual({ batchGets, appends }, { batchGets: 1, appends: 1 });
  assert.deepEqual(plain(sheetsApi.calls[0].ranges), ["'subtasks'!1:1"]);
  const append = sheetsApi.calls.find((x) => x.method === 'append');
  assert.deepEqual([append.range, append.valueInputOption], ["'subtasks'!A1", 'RAW']);
  const read = fresh().SUBTASK;
  assert.deepEqual(plain(result.map((w) => read.get(w.id)._row)), plain(result.map((w) => w._row)));
});

test('1 行の更新: 行番号（rowHint）で見出しとその行と preload の表を 1 回で読み、その行に書く', () => {
  const { fresh, count, sheetsApi, subtasks } = setup();
  const subtask = subtasks()[0];
  const t = fresh();
  const guarded = [];
  const { result, ranges, batchGets, updates } = count(() => t.SUBTASK.update(subtask.id, { pic: '山田' }, {
    expectedVersion: 1, rowHint: subtask._row, preload: [t.TASK],
    guard: (current) => { guarded.push([current.id, t.TASK.get(current.taskId).title]); },
  }));
  assert.equal(result.ok, true);
  assert.equal(result.record._row, subtask._row);
  assert.deepEqual({ ranges, batchGets, updates }, { ranges: 0, batchGets: 1, updates: 1 });
  assert.deepEqual(plain(sheetsApi.calls[0].ranges), ["'subtasks'!1:1", `'subtasks'!${subtask._row}:${subtask._row}`, "'tasks'"]);
  assert.deepEqual(guarded, [[subtask.id, 'タスク0']], 'guard は読み直した行と preload の表で確かめる');
});

test('1 行の更新: guard が投げたら書かない', () => {
  const { fresh, count, subtasks } = setup();
  const subtask = subtasks()[0];
  const t = fresh();
  const { updates } = count(() => assert.throws(() => t.SUBTASK.update(subtask.id, { pic: '山田' }, {
    rowHint: subtask._row, guard: () => { throw new Error('アーカイブ済み'); },
  }), /アーカイブ済み/));
  assert.equal(updates, 0);
});

test('1 行の更新: 行番号が古い（行が動いた）ときは、ID 列から探し直して正しい行に書く', () => {
  const { fresh, subtasks } = setup();
  const [w1, w2] = subtasks();
  const res = fresh().SUBTASK.update(w1.id, { name: '改名' }, { expectedVersion: 1, rowHint: w2._row });
  assert.equal(res.ok, true);
  const read = fresh().SUBTASK;
  assert.deepEqual([read.get(w1.id).name, read.get(w2.id).name], ['改名', w2.name]);
});

test('まとめた更新（updateMany）: 10 行 × 2 項目でも、読み込み 1 回（見出しと 10 行と preload の表）、書き込み 1 回', () => {
  const { fresh, count, sheetsApi, subtasks } = setup();
  const targets = subtasks().slice(0, 10);
  const t = fresh();
  const { result, ranges, batchGets, updates, batchUpdates } = count(() => t.SUBTASK.updateMany(
    targets.map((w) => ({ id: w.id, changes: { pic: '山田', actualHours: 1 }, expectedVersion: 1, rowHint: w._row })), 'tester', { preload: [t.TASK] }));
  assert.ok(result.every((r) => r.ok));
  assert.deepEqual({ ranges, batchGets, updates, batchUpdates }, { ranges: 0, batchGets: 1, updates: 0, batchUpdates: 1 });
  assert.equal(plain(sheetsApi.calls[0].ranges).length, 1 + 10 + 1);
  assert.equal(plain(sheetsApi.calls[0].ranges).at(-1), "'tasks'");
  const read = fresh().SUBTASK;
  assert.deepEqual(targets.map((w) => [read.get(w.id).pic, read.get(w.id).actualHours, read.get(w.id).version]), targets.map(() => ['山田', 1, 2]));
});

test('まとめた更新: 行番号が古い行だけ ID 列から探し直す（ID 列 1 回・その行 1 回）。ほかの行・人が足した列はそのまま', () => {
  const { fresh, count, sheet, subtasks } = setup();
  const [w1, w2, w3] = subtasks();
  const s = sheet('subtasks');
  const extra = s.getLastColumn() + 1;
  s.setCell(1, extra, '集計用');
  s.setCell(w1._row, extra, '=F2*2');
  const { result, batchGets, batchUpdates } = count(() => fresh().SUBTASK.updateMany([
    { id: w1.id, changes: { name: '改名1' }, expectedVersion: 1, rowHint: w3._row },   // 古い行番号
    { id: w2.id, changes: { name: '改名2' }, expectedVersion: 1, rowHint: w2._row },
  ]));
  assert.ok(result.every((r) => r.ok));
  assert.deepEqual({ batchGets, batchUpdates }, { batchGets: 3, batchUpdates: 1 });
  const read = fresh().SUBTASK;
  assert.deepEqual([read.get(w1.id).name, read.get(w2.id).name, read.get(w3.id).name], ['改名1', '改名2', w3.name]);
  assert.equal(s.getRange(w1._row, extra).getValues()[0][0], '=F2*2');
});

test('まとめた更新: 結果は行ごと（版が違う・見つからない・guard が断った行は書かず、ほかの行は書く）。同じ ID は 2 回渡せない', () => {
  const { fresh, subtasks } = setup();
  const [w1, w2, w3] = subtasks();
  const res = plain(fresh().SUBTASK.updateMany([
    { id: w1.id, changes: { name: 'a' }, expectedVersion: 9 },
    { id: 'none', changes: { name: 'b' } },
    { id: w2.id, changes: { name: 'c' } },
    { id: w3.id, changes: { name: 'd' } },
  ], 'tester', { guard: (current) => (current.id === w2.id ? '書けません' : '') }));
  assert.deepEqual(res.map((r) => [r.ok, r.conflict || r.notFound || r.rejected || r.record.name]),
    [[false, true], [false, true], [false, '書けません'], [true, 'd']]);
  const read = fresh().SUBTASK;
  assert.deepEqual([read.get(w1.id).name, read.get(w2.id).name, read.get(w3.id).name], [w1.name, w2.name, 'd']);
  assert.throws(() => fresh().SUBTASK.updateMany([{ id: w1.id, changes: {} }, { id: w1.id, changes: {} }]), /同じ ID が複数あります/);
});

test('削除（deleteById）: rowHint が合っていれば、読み込み 1 回（見出し・行・preload の表）・書き込み 1 回。外れたら ID 列と削除の列を 1 回で読んで探す', () => {
  const { fresh, count, sheetsApi, subtasks } = setup();
  const [w1, w2] = subtasks();
  const t = fresh();
  const hit = count(() => t.SUBTASK.deleteById(w1.id, { expectedVersion: 1, rowHint: w1._row, preload: [t.TASK] }));
  assert.equal(hit.result.ok, true);
  assert.deepEqual({ batchGets: hit.batchGets, updates: hit.updates, spreadsheetBatchUpdates: hit.spreadsheetBatchUpdates },
    { batchGets: 1, updates: 1, spreadsheetBatchUpdates: 0 });
  assert.deepEqual(plain(sheetsApi.calls[0].ranges), ["'subtasks'!1:1", `'subtasks'!${w1._row}:${w1._row}`, "'tasks'"]);
  const miss = count(() => fresh().SUBTASK.deleteById(w2.id, { expectedVersion: 1, rowHint: w1._row }));
  assert.deepEqual([miss.batchGets, miss.updates], [3, 1], '見出しと外れた行・ID 列と削除の列・その行');
  assert.equal(plain(sheetsApi.calls[1].ranges).length, 2);
});

test('rowHint がシートの行数より大きくても（人がシートの下の空行を消したなど）、外れた rowHint として ID 列から探す', () => {
  const { fresh, count, subtasks, sheet } = setup();
  const [w1, w2, w3] = subtasks();
  sheet('subtasks').maxRows = 70;   // 本物の Sheets API は、行数より下の範囲を読むとリクエスト全体を失敗にする
  const one = count(() => fresh().SUBTASK.update(w1.id, { name: '直した' }, { expectedVersion: 1, rowHint: 500 }));
  assert.equal(one.result.ok, true);
  assert.deepEqual([one.batchGets, one.updates], [4, 1], '失敗した 1 回・見出し・ID 列と削除の列・その行');
  const many = count(() => fresh().SUBTASK.updateMany([
    { id: w2.id, changes: { name: '直した2' }, rowHint: 500 }, { id: w3.id, changes: { name: '直した3' }, rowHint: w3._row }]));
  assert.ok(many.result.every((r) => r.ok));
  const read = fresh().SUBTASK;
  assert.deepEqual([read.get(w1.id).name, read.get(w2.id).name, read.get(w3.id).name], ['直した', '直した2', '直した3']);
  assert.equal('_partition' in read.get(w1.id), false, '区画の無い表のレコードには _partition が無い');
  assert.throws(() => fresh().SUBTASK.deleteById('none', { rowHint: 500 }), (e) => e.name === 'GssdbError');
});

test('範囲で読む（readRange）: 区画・索引の無い表は、全体を 1 回で読む', () => {
  const { fresh, count, sheetsApi } = setup();
  const { result, batchGets } = count(() => fresh().SUBTASK.readRange('sortOrder', { from: 'n000002' }));
  assert.equal(batchGets, 1);
  assert.deepEqual(plain(sheetsApi.calls[0].ranges), ["'subtasks'"]);
  assert.equal(result.length, 40);
});

/** 作業記録を年で分けた定義（SAMPLE_PARTITIONED_DB）で、2025・2026 の区画に 1 行ずつ */
function partitioned() {
  const app = boot({ prepare: false });
  const def = app.gas.get('SAMPLE_PARTITIONED_DB');
  app.c.gssdbPrepareDb_(def);
  const open = () => app.c.gssdbOpen_(def);
  open().WORK_LOG.insertMany([
    { id: 'a', name: 'a', start: new Date(2025, 5, 1) }, { id: 'b', name: 'b', start: new Date(2026, 5, 1) }], 'tester');
  return { ...app, open };
}

test('範囲で読む（区画の表）: 区画の列なら、範囲の区画と preload の表を 1 回で読む（目録がキャッシュに無ければ、その前に 1 回）', () => {
  const { open, count, sheetsApi } = partitioned();
  const from = new Date(2026, 0, 1);
  const first = count(() => { const t = open(); return t.WORK_LOG.readRange('start', { from, preload: [t.TASK] }); });
  assert.equal(first.batchGets, 2);
  assert.deepEqual(plain(sheetsApi.calls.map((x) => x.ranges)), [["'_gssdb_catalog'"], ["'work_logs_2026'", "'tasks'"]]);
  const second = count(() => { const t = open(); return t.WORK_LOG.readRange('start', { from, preload: [t.TASK] }); });
  assert.equal(second.batchGets, 1, '目録はキャッシュから');
  assert.deepEqual(plain(second.result.map((r) => r.id)), ['b']);
});

test('1 行の更新（区画の表）: rowHint が合えば、区画を移るときも読み込み 1 回・書き込み 1 回（spreadsheets.batchUpdate）', () => {
  const { open, count } = partitioned();
  const b = open().WORK_LOG.get('b');
  const same = count(() => open().WORK_LOG.update('b', { name: 'b2' }, { expectedVersion: 1, rowHint: b._row }));
  assert.deepEqual([same.batchGets, same.spreadsheetBatchUpdates, same.updates], [1, 1, 0]);
  const moved = count(() => open().WORK_LOG.update('b', { start: new Date(2025, 6, 1) }, { expectedVersion: 2, rowHint: b._row }));
  assert.deepEqual([moved.batchGets, moved.spreadsheetBatchUpdates], [1, 1]);
  assert.deepEqual(plain(open().WORK_LOG.readRange('start', { to: new Date(2026, 0, 1) }).map((r) => r.id)), ['a', 'b']);
});

/** 作業記録に開始と記録者の索引を持たせた定義（SAMPLE_INDEXED_DB）で、1〜3 月に 2 行ずつ足し、DB の準備で索引を作る。案内はキャッシュに入れておく */
function indexed() {
  const app = boot({ prepare: false });
  const def = app.gas.get('SAMPLE_INDEXED_DB');
  app.c.gssdbPrepareDb_(def);
  const open = () => app.c.gssdbOpen_(def);
  open().WORK_LOG.insertMany([1, 2, 3].flatMap((m) => [{ id: `m${m}a`, name: 'a', start: new Date(2026, m - 1, 5) }, { id: `m${m}b`, name: 'b', start: new Date(2026, m - 1, 20) }]), 'tester');
  app.c.gssdbPrepareDb_(def);
  open().WORK_LOG.get('m1a');
  return { ...app, open };
}

test('範囲で読む（索引のある表）: 索引の列なら、1 回目に見出し・索引・preload の表、2 回目に範囲の行と、索引に載せた最後の行から下だけを読む', () => {
  const { open, count, sheetsApi } = indexed();
  const { result, batchGets } = count(() => { const t = open(); return t.WORK_LOG.readRange('start', { from: new Date(2026, 1, 1), to: new Date(2026, 2, 1), preload: [t.TASK] }); });
  assert.equal(batchGets, 2);
  const [first, second] = plain(sheetsApi.calls.map((x) => x.ranges));
  assert.deepEqual([first[0], first.at(-1)], ["'work_logs'!1:1", "'tasks'"]);
  assert.ok(first.slice(1, -1).every((r) => /^'_gssdb_index'!A\d+:E\d+$/.test(r)), first.join(' '));
  assert.deepEqual(second, ["'work_logs'!A4:M5", "'work_logs'!A7:M"]);
  assert.deepEqual(plain(result.map((r) => r.id)), ['m2a', 'm2b']);
});

test('追加（索引のある表）: 読み込み 1 回（見出しと、索引に載せた最後の行の記録）・append 1 回。索引は書かない', () => {
  const { open, count, sheetsApi } = indexed();
  const added = count(() => open().WORK_LOG.insertMany([{ id: 'x', name: 'x', start: new Date(2026, 2, 25) }], 'tester'));
  assert.deepEqual(plain(sheetsApi.calls.map((x) => x.method)), ['batchGet', 'append']);
  assert.equal(added.result[0]._row, 8);
});

test('1 行の更新（索引のある表）: 索引の列を変えなければ、読み込み 1 回・書き込み 1 回。変えるときは、索引のページを読む 1 回が増え、行と索引を 1 回で書く', () => {
  const { open, count, sheetsApi } = indexed();
  const same = count(() => open().WORK_LOG.update('m1a', { name: 'x' }, { expectedVersion: 1, rowHint: 2 }));
  assert.deepEqual([same.batchGets, same.updates, same.spreadsheetBatchUpdates], [1, 1, 0]);
  assert.deepEqual(plain(sheetsApi.calls[0].ranges), ["'work_logs'!1:1", "'work_logs'!2:2"]);
  const moved = count(() => open().WORK_LOG.update('m1a', { start: new Date(2026, 5, 1) }, { expectedVersion: 2, rowHint: 2 }));
  assert.deepEqual([moved.batchGets, moved.updates, moved.spreadsheetBatchUpdates], [2, 0, 1]);
});

test('更新は、定義の列より右に人が足した列（数式など）に触らない', () => {
  const { fresh, sheet, subtasks } = setup();
  const s = sheet('subtasks');
  const subtask = subtasks()[0];
  const extra = s.getLastColumn() + 1;
  s.setCell(1, extra, '集計用');
  s.setCell(subtask._row, extra, '=F2*2');
  fresh().SUBTASK.update(subtask.id, { name: '改名' }, { rowHint: subtask._row });
  assert.equal(s.getRange(subtask._row, extra).getValues()[0][0], '=F2*2');
});

test('Sheets API が失敗したときは、高度なサービスの確認を案内するエラー。シートが無いせいならDB の準備を案内する', () => {
  const { fresh, sheetsApi, active } = setup();
  sheetsApi.fail = true;
  assert.throws(() => fresh().TASK.readAll(), (e) => e.name !== 'GssdbError' && /高度なサービス Sheets が有効か/.test(e.message));
  sheetsApi.fail = false;
  active.sheets = active.sheets.filter((s) => s.name !== 'people');
  assert.throws(() => fresh().PERSON.readAll(), (e) => e.name === 'GssdbError' && /シート「people」がありません。DB の準備/.test(e.message));
});

test('Sheets API の日付（通し番号）を、日付・日時に戻す', () => {
  const { t, c, fresh } = setup();
  const [w] = t.SUBTASK.insertMany([{ taskId: 't1', name: '日付', dueDate: new Date(2026, 11, 10), actualStart: new Date(2024, 1, 29), sortOrder: 9 }]);
  const updated = t.SUBTASK.get(w.id).updatedAt;
  const f = fresh();
  c.gssdbLoad_([f.SUBTASK]);
  const read = f.SUBTASK.get(w.id);
  const ymd = (d) => [d.getFullYear(), d.getMonth() + 1, d.getDate()];
  assert.deepEqual(ymd(read.dueDate), [2026, 12, 10]);
  assert.deepEqual(ymd(read.actualStart), [2024, 2, 29]);
  assert.equal(read.updatedAt.getTime(), Math.floor(updated.getTime() / 1000) * 1000, '日時は秒まで戻る');
  assert.equal(read.plannedEnd, null, '行の末尾の空のセル（Sheets API は返さない）は空');
});
