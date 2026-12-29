/**
 * readBy・gssdbLoad_ の { table, by } で、要る行だけを読む（src/gssdb/readBy.js。ADR 0021）と、複数の条件。
 * 架空の定義（test/fixtures/sampleDb.js）を使う。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

const ids = (records) => plain(records.map((r) => r.id));
const at = (y, m, d) => new Date(y, m - 1, d, 9);

function rboot(name = 'SAMPLE_DB') {
  const app = boot({ prepare: false });
  const def = app.gas.get(name);
  app.c.gssdbPrepareDb_(def);
  const values = app.globals.Sheets.Spreadsheets.Values;
  const original = values.batchGet;
  const hooks = [];
  let busy = false;   // はさんだ処理の中の通信は、数えず、ほかの処理もはさまない
  values.batchGet = (...args) => {
    for (const hook of busy ? [] : hooks) {
      hook.count++;
      if (hook.count !== hook.n && !(hook.every && hook.count > hook.n && (hook.count - hook.n) % 2 === 0)) continue;
      const own = app.sheetsApi.calls.splice(0);
      busy = true;
      try {
        hook.fn();
      } finally {
        busy = false;
        app.sheetsApi.calls.splice(0, Infinity, ...own);
      }
    }
    return original(...args);
  };
  return { ...app, def, open: () => app.c.gssdbOpen_(def),
    /** batchGet ごとの範囲 */
    ranges: () => plain(app.sheetsApi.calls.filter((x) => x.method === 'batchGet').map((x) => x.ranges)),
    /** これから n 回目（1 から）の batchGet の前に、ほかの人の書き込み（fn）をはさむ。every なら、n 回目からの 1 回おきに毎回 */
    before(n, fn, every = false) { hooks.push({ n, fn, every, count: 0 }); },
    clearHooks() { hooks.length = 0; } };
}

/** サブタスク 300 行（t0 の行は 2・102・202 行目）と、作業記録 300 行 */
function seed(app) {
  const t = app.open();
  t.SUBTASK.insertMany(Array.from({ length: 300 }, (_, i) => ({ id: `s${i}`, taskId: `t${i % 100}`, name: i % 2 ? 'odd' : 'even', progress: i })), 'u');
  t.DAY_NOTE.insertMany(Array.from({ length: 300 }, (_, i) => ({ id: `d${i}`, kind: `k${i % 150}` })), 'u');
  return app;
}

const col = (app, sheet, name) => app.sheet(sheet).dump()[0].indexOf(name) + 1;
const letterOf = (no) => String.fromCharCode(64 + no);

test('readBy: 見出し → ID・条件・削除の列 → 合う行の 3 回で読み、表の全部は読まない。見出しを読んでいれば 2 回。同じ条件なら通信しない', () => {
  const app = seed(rboot());
  const t = app.open();
  const first = app.count(() => t.SUBTASK.readBy('taskId', 't0'));
  assert.deepEqual(ids(first.result), ['s0', 's100', 's200']);
  const column = (name) => { const l = letterOf(col(app, 'subtasks', name)); return `'subtasks'!${l}2:${l}`; };
  const right = letterOf(app.sheet('subtasks').getLastColumn());
  assert.deepEqual(app.ranges(), [["'subtasks'!1:1"], [column('id'), column('task_id'), column('deleted')],
    [2, 102, 202].map((r) => `'subtasks'!A${r}:${right}${r}`)]);
  assert.equal(app.count(() => t.SUBTASK.readBy({ taskId: 't0' })).batchGets, 0, '書き方が違っても同じ条件');
  assert.equal(app.count(() => t.SUBTASK.readBy('taskId', 't1')).batchGets, 2, '見出しは読んである');
  first.result[0].name = '書き換え';
  assert.equal(t.SUBTASK.readBy('taskId', 't0')[0].name, 'even', '返すのはコピー');
});

test('gssdbLoad_: 複数の表を別の条件で、それぞれの回を 1 回にまとめる。全部を読む表は最初の回と一緒に読む。見出しは headersOf で先に読める', () => {
  const app = seed(rboot());
  const both = (t) => [{ table: t.SUBTASK, by: { taskId: 't7' } }, { table: t.DAY_NOTE, column: 'kind', value: 'k3' }];
  const t = app.open();
  assert.equal(app.count(() => app.c.gssdbLoad_([...both(t), t.TASK])).batchGets, 3);
  assert.ok(app.ranges()[0].includes("'tasks'"));
  assert.ok(app.ranges().flat().every((r) => r === "'tasks'" || r.includes('!')), '要る行だけの表は、シートの全部を読まない');
  const after = app.count(() => [t.SUBTASK.readBy('taskId', 't7'), t.DAY_NOTE.readBy('kind', 'k3'), t.TASK.readAll()].map(ids));
  assert.deepEqual([after.result, after.batchGets], [[['s7', 's107', 's207'], ['d3', 'd153'], []], 0]);
  const f = app.open();
  app.c.gssdbLoad_([f.TEMPLATE], { headersOf: [f.SUBTASK, f.DAY_NOTE] });
  assert.equal(app.count(() => app.c.gssdbLoad_([...both(f), f.TASK])).batchGets, 2);
  assert.equal(app.count(() => app.c.gssdbLoad_([f.SUBTASK, { table: f.SUBTASK, by: { taskId: 't1' } }])).batchGets, 1, '同じ表の全部も渡せば、全部だけを読む');
  assert.equal(app.count(() => f.SUBTASK.readBy('taskId', 't1')).batchGets, 0);
});

test('合う行が 0 件: 行は読みに行かず、そのあとの readBy も通信しない。空の配列は通信せずに空（区画の表は目録も読まない）', () => {
  const app = seed(rboot());
  const t = app.open();
  const none = app.count(() => app.c.gssdbLoad_([{ table: t.SUBTASK, by: { taskId: 'none' } }]));
  assert.equal(none.batchGets, 2, '見出しと列だけ');
  const again = app.count(() => t.SUBTASK.readBy('taskId', 'none'));
  assert.deepEqual([plain(again.result), again.batchGets], [[], 0]);
  const p = rboot('SAMPLE_PARTITIONED_DB').open();
  const empty = app.count(() => [app.open().SUBTASK.readBy({ taskId: [], name: 'odd' }), p.WORK_LOG.readBy('name', [])]);
  assert.deepEqual([plain(empty.result), empty.batchGets], [[[], []], 0]);
});

test('複数の条件: すべてに合う行。値が配列なら、どれかに合う行。順はシートの行の順', () => {
  const app = seed(rboot());
  const t = app.open();
  assert.deepEqual(ids(t.SUBTASK.readBy({ taskId: ['t4', 't3'] })), ['s3', 's4', 's103', 's104', 's203', 's204']);
  assert.equal(app.count(() => t.SUBTASK.readBy({ taskId: ['t3', 't4', 't3'] })).batchGets, 0, '値の順・重なりが違っても同じ条件');
  assert.deepEqual(ids(t.SUBTASK.readBy({ taskId: ['t3', 't4'], name: 'odd', progress: [3, 104, 203] })), ['s3', 's203']);
  assert.throws(() => t.SUBTASK.readBy({}), /条件（.*）がありません/);
  assert.throws(() => t.SUBTASK.readBy(undefined), /条件（.*）がありません/);
  assert.throws(() => t.SUBTASK.readBy({ taskId: 't3', nothing: 1 }), /項目「nothing」は表「subtasks」にありません/);
  assert.throws(() => t.SUBTASK.readBy({ taskId: undefined }), /項目「taskId」の値が空です/);
  assert.throws(() => t.SUBTASK.readBy({ taskId: ['t3', ''] }), /項目「taskId」の値が空です/);
  assert.throws(() => app.c.gssdbLoad_([{ table: t.TASK, by: { archived: ['false'] } }]), /true か false を渡してください/);
});

test('近い行は 1 つの範囲にまとめる。離れた行が多くても、範囲の長さを抑えて 1 回で読み、全部が返る', () => {
  const app = rboot();
  const t = app.open();
  // near は 10 行おき、far は 40 行おき（範囲の長さの目安を超える数）
  t.SUBTASK.insertMany(Array.from({ length: 6000 }, (_, i) => ({ id: `s${i}`, taskId: i % 40 === 0 ? 'far' : i < 300 && i % 10 === 5 ? 'near' : 'x' })), 'u');
  assert.equal(app.count(() => t.SUBTASK.readBy('taskId', 'near')).batchGets, 2);
  assert.equal(app.ranges()[1].length, 1);
  const far = app.count(() => t.SUBTASK.readBy('taskId', 'far'));
  assert.deepEqual(ids(far.result), Array.from({ length: 150 }, (_, i) => `s${i * 40}`));
  assert.equal(far.batchGets, 2);
  const rows = app.ranges()[1];
  assert.ok(rows.length > 10 && rows.length < 150, `${rows.length} 個の範囲`);
  assert.ok(rows.map((r) => `&ranges=${encodeURIComponent(r)}`).join('').length <= app.gas.get('GSSDB_SCAN_QUERY_LENGTH'));
});

/** t0 の行（s0・s100・s200）を探す間に fn をはさみ、結果と回数を返す */
function race(fn, { every = false } = {}) {
  const app = seed(rboot());
  const t = app.open();
  t.SUBTASK.readColumns(['id']);   // 見出しを読んでおく（このあとは 1 回目が列、2 回目が行）
  app.before(2, () => fn(app), every);
  const got = app.count(() => t.SUBTASK.readBy('taskId', 't0'));
  return { app, t, rows: got.result, batchGets: got.batchGets };
}

test('2 回の通信の間に、人が行を消した・並べ替えた: 探し直して、正しい行を返す', () => {
  const deleted = race((app) => app.sheet('subtasks').deleteRow(50));
  assert.deepEqual([ids(deleted.rows), plain(deleted.rows.map((r) => r._row)), deleted.batchGets], [['s0', 's100', 's200'], [2, 101, 201], 4]);
  const own = race((app) => app.sheet('subtasks').deleteRow(102));
  assert.deepEqual(ids(own.rows), ['s0', 's200']);
  const sorted = race((app) => {
    const s = app.sheet('subtasks');
    const [header, ...rows] = s.dump();
    s.clear().setRows([header, ...rows.reverse()]);
  });
  assert.deepEqual([ids(sorted.rows), sorted.batchGets], [['s200', 's100', 's0'], 4]);
  assert.ok(sorted.rows.every((r) => r.taskId === 't0'));
});

test('2 回の通信の間に、合った行がシートの行数より下になった: 失敗せずに探し直す', () => {
  const { rows, batchGets } = race((app) => app.sheet('subtasks').deleteRows(150, app.sheet('subtasks').getMaxRows() - 149));
  assert.deepEqual([ids(rows), batchGets], [['s0', 's100'], 4]);
});

test('2 回の通信の間に、値が変わった・消えた行は返さない。ほかの列の変更は新しい値で返す。後から合うようになった行は入らない', () => {
  const { rows, batchGets } = race((app) => {
    const o = app.open().SUBTASK;
    o.update('s0', { taskId: 't1' });
    o.deleteById('s100');
    o.update('s200', { name: '新しい' });
    o.update('s5', { taskId: 't0' });
  });
  assert.deepEqual([ids(rows), rows[0].name, rows[0].version, batchGets], [['s200'], '新しい', 2, 2]);
});

test('探し直しは 1 回まで。それでも行が動いていれば、全部を読んで返す', () => {
  const { t, app, rows, batchGets } = race((a) => a.sheet('subtasks').deleteRow(50), { every: true });
  assert.deepEqual([ids(rows), batchGets], [['s0', 's100', 's200'], 5]);
  assert.equal(app.count(() => t.SUBTASK.readAll()).batchGets, 0);
});

test('全部を読むのも失敗したら Error にする（欠けた結果を返さず、次に読むときにも残さない）', () => {
  const app = seed(rboot());
  const t = app.open();
  t.SUBTASK.readColumns(['id']);
  app.before(2, () => app.sheet('subtasks').deleteRow(50), true);
  app.before(5, () => { throw new Error('response too large'); });
  app.count(() => assert.throws(() => t.SUBTASK.readBy('taskId', 't0'), /response too large/));
  assert.equal(app.ranges().length, 4, '5 回目（全部を読む）で失敗した');
  app.clearHooks();
  assert.deepEqual(ids(t.SUBTASK.readBy('taskId', 't0')), ['s0', 's100', 's200']);
});

test('いくつかの表を読み、片方だけが動いていたら、その表だけを探し直す・全部を読む', () => {
  for (const [every, batchGets] of [[false, 4], [true, 5]]) {
    const app = seed(rboot());
    const t = app.open();
    app.c.gssdbLoad_([], { headersOf: [t.SUBTASK, t.DAY_NOTE] });
    app.before(2, () => app.sheet('subtasks').deleteRow(50), every);
    const got = app.count(() => app.c.gssdbLoad_([{ table: t.SUBTASK, by: { taskId: 't0' } }, { table: t.DAY_NOTE, by: { kind: 'k3' } }]));
    assert.equal(got.batchGets, batchGets);
    assert.ok(app.ranges().slice(0, 2).every((ranges) => ranges.some((r) => r.startsWith("'day_notes'"))));
    assert.ok(app.ranges().slice(2).flat().every((r) => r.startsWith("'subtasks'")), '合った表は読み直さない');
    const after = app.count(() => [t.SUBTASK.readBy('taskId', 't0'), t.DAY_NOTE.readBy('kind', 'k3')].map(ids));
    assert.deepEqual([after.result, after.batchGets], [[['s0', 's100', 's200'], ['d3', 'd153']], 0]);
  }
});

test('探し直す間にも新しい区画へ移ったら、目録を読み直してから全部を読み、移った先の行を返す', () => {
  const app = rboot('SAMPLE_PARTITIONED_DB');
  app.open().WORK_LOG.insertMany([{ id: 'a', name: 'x', start: at(2025, 5, 1) }, { id: 'b', name: 'x', start: at(2025, 6, 1) }], 'u');
  const t = app.open();
  t.WORK_LOG.readColumns(['id']);
  // 1 回目: 列、2 回目: 行（a が 2030 へ）、3: 目録、4: 新しい区画の見出し、5: 列、6: 行（a が 2031 へ）、7: 目録、8: 全部
  app.before(6, () => app.open().WORK_LOG.update('a', { start: at(2031, 1, 1) }));
  app.before(2, () => app.open().WORK_LOG.update('a', { start: at(2030, 1, 1) }));
  const got = app.count(() => t.WORK_LOG.readBy('name', 'x'));
  assert.deepEqual([plain(got.result.map((r) => [r.id, r._partition])), got.batchGets], [[['b', '2025'], ['a', '2031']], 8]);
});

test('2 回の通信の間に行が区画を移った: 移った先の行を 1 つだけ返す（読んだあとに作られた区画でも）', () => {
  for (const year of [2026, 2030]) {
    const app = rboot('SAMPLE_PARTITIONED_DB');
    app.open().WORK_LOG.insertMany([2025, 2026].flatMap((y) => Array.from({ length: 60 }, (_, i) => (
      { id: `${y}-${i}`, name: `n${i % 30}`, start: at(y, 5, 1) }))), 'u');
    const t = app.open();
    t.WORK_LOG.readColumns(['id']);
    app.before(2, () => app.open().WORK_LOG.update('2025-3', { start: at(year, 6, 1) }));
    const { result: rows, batchGets } = app.count(() => t.WORK_LOG.readBy('name', 'n3'));
    assert.equal(batchGets, year === 2026 ? 5 : 6, '目録の 1 回と、新しい区画なら見出しの 1 回が増える');
    assert.deepEqual(ids(rows).sort(), ['2025-3', '2025-33', '2026-3', '2026-33']);
    assert.equal(rows.find((r) => r.id === '2025-3')._partition, String(year));
  }
  const app = rboot('SAMPLE_PARTITIONED_DB');
  app.open().WORK_LOG.insertMany([{ id: 'a', name: 'x', start: at(2025, 5, 1) }, { id: 'b', name: 'x', start: at(2026, 5, 1) }], 'u');
  const t = app.open();
  t.WORK_LOG.readColumns(['id']);
  app.before(2, () => app.open().WORK_LOG.update('a', { start: at(2026, 6, 1), name: 'y' }));
  assert.deepEqual(ids(t.WORK_LOG.readBy('name', 'x')), ['b'], '移った先で条件に合わなければ返さない');
});

test('一部の行だけを読んだ表は「全部を読んだ」としない: readAll・get・readRange・readColumns・gssdbWriteBatch_ は全部で動く', () => {
  const app = seed(rboot());
  const after = (fn) => {
    const t = app.open();
    t.SUBTASK.readBy('taskId', 't0');
    return fn(t.SUBTASK, t);
  };
  assert.equal(after((s) => s.readAll().length), 300);
  assert.deepEqual(after((s) => [s.get('s5').id, s.get('none')]), ['s5', null]);
  assert.equal(after((s) => s.readRange('progress', { from: 290 }).length), 10);
  assert.equal(after((s) => s.readColumns(['id']).length), 300);
  assert.throws(() => after((s) => app.c.gssdbWriteBatch_([{ table: s, inserts: [{ id: 's5' }] }], 'u')), /ID「s5」はすでにあります/);
  const ok = after((s) => app.c.gssdbWriteBatch_([{ table: s, updates: [{ id: 's5', changes: { name: 'x' }, expectedVersion: 1 }, { id: 's100', changes: { name: 'y' }, expectedVersion: 1 }] }], 'u'));
  assert.equal(ok.ok, true);
  assert.deepEqual(['s5', 's100'].map((id) => app.open().SUBTASK.get(id).name), ['x', 'y']);
});

test('gssdbWriteBatch_: 一部の区画・範囲だけを読んだあとに readBy で受け取った、範囲の外の行も直せる', () => {
  const app = rboot('SAMPLE_PARTITIONED_DB');
  app.open().WORK_LOG.insertMany([{ id: 'a', name: 'x', start: at(2025, 5, 1) }, { id: 'b', name: 'x', start: at(2026, 5, 1) }], 'u');
  const t = app.open();
  t.WORK_LOG.readBy('start', at(2026, 5, 1));
  const updates = t.WORK_LOG.readBy('name', 'x').map((r) => ({ id: r.id, changes: { name: 'y' }, expectedVersion: r.version }));
  assert.equal(app.c.gssdbWriteBatch_([{ table: t.WORK_LOG, updates }], 'u').ok, true);
  assert.deepEqual(ids(app.open().WORK_LOG.readBy('name', 'y')), ['a', 'b']);
  const ix = rboot('SAMPLE_INDEXED_DB');
  for (const m of [1, 2, 3, 4]) ix.open().WORK_LOG.insertMany([1, 2].map((d) => ({ id: `m${m}${d}`, name: `n${d}`, start: at(2026, m, d) })), 'u');
  const i = ix.open();
  i.WORK_LOG.readRange('start', { from: at(2026, 4, 1) });
  assert.deepEqual(ids(i.WORK_LOG.readBy('name', 'n1')), ['m11', 'm21', 'm31', 'm41']);
  assert.equal(ix.c.gssdbWriteBatch_([{ table: i.WORK_LOG, updates: [{ id: 'm11', changes: { name: 'z' } }] }], 'u').ok, true);
});

test('同じ実行の中でその表に書いたら、書く前の結果を返さない（どの書き方でも。ほかの表に書いても捨てない）', () => {
  const writes = {
    insertMany: (s) => s.insertMany([{ id: 'n', taskId: 't0' }], 'u'),
    update: (s) => s.update('s0', { taskId: 't1' }),
    updateMany: (s) => s.updateMany([{ id: 's0', changes: { name: '直した' } }]),
    deleteById: (s) => s.deleteById('s100'),
    gssdbWriteBatch_: (s, c) => c.gssdbWriteBatch_([{ table: s, inserts: [{ id: 'n', taskId: 't0' }], updates: [{ id: 's0', changes: { name: 'b' } }] }], 'u'),
    gssdbDeleteRecords_: (s, c) => c.gssdbDeleteRecords_([{ table: s, records: s.readBy('taskId', 't0').slice(0, 1) }], 'u'),
  };
  const strip = (records) => plain(records.map(({ _row, ...rest }) => rest));
  for (const [name, write] of Object.entries(writes)) {
    const app = seed(rboot());
    const t = app.open();
    const before = strip(t.SUBTASK.readBy('taskId', 't0'));
    t.DAY_NOTE.insertMany([{ id: 'other' }], 'u');
    assert.equal(app.count(() => t.SUBTASK.readBy('taskId', 't0')).batchGets, 0, name);
    write(t.SUBTASK, app.c);
    const got = strip(t.SUBTASK.readBy('taskId', 't0'));
    assert.notDeepEqual(got, before, name);
    assert.deepEqual(got, strip(app.open().SUBTASK.readAll().filter((r) => r.taskId === 't0')), name);
  }
});

test('区画の表: 条件に区画の列があれば、その区画の中だけを探す。区画の列だけの条件は、今までどおり区画の全部を 1 回で読む', () => {
  const app = rboot('SAMPLE_FLAG_PARTITIONED_DB');
  app.open().TASK.insertMany(Array.from({ length: 200 }, (_, i) => ({ id: `t${i}`, project: `p${i % 50}`, archived: i % 100 >= 50 })), 'u');
  app.open().TASK.readAll();   // 目録をキャッシュに入れる
  const t = app.open();
  const got = app.count(() => t.TASK.readBy({ project: 'p2', archived: false }));
  assert.deepEqual([ids(got.result), got.batchGets], [['t2', 't102'], 3]);
  assert.ok(app.ranges().flat().every((r) => r.startsWith("'tasks_active'!")));
  const both = app.open();
  assert.equal(app.count(() => both.TASK.readBy('archived', [true, false])).batchGets, 1);
  assert.deepEqual(app.ranges(), [["'tasks_active'", "'tasks_archived'"]]);
  assert.equal(app.count(() => both.TASK.readBy({ project: 'p2', archived: false })).batchGets, 0, '全部を読んであれば通信しない');
});

test('全部を読むもの: versioned でない表（キャッシュを使う）と、boolean の列が false だけの条件（空のセルの行も落とさない）', () => {
  const app = seed(rboot());
  app.open().PERSON.insertMany([{ person: 'a', active: true }, { person: 'b', active: true }]);
  app.open().PERSON.readAll();
  assert.equal(app.count(() => app.open().PERSON.readBy({ person: 'b' })).batchGets, 0, 'キャッシュから読む');
  app.open().TASK.insertMany([{ id: 'x', title: 'a' }], 'u');
  app.sheet('tasks').setCell(3, col(app, 'tasks', 'title'), '人が題名だけを書いた行');
  const t = app.open();
  const got = app.count(() => t.TASK.readBy('archived', false));
  assert.deepEqual([plain(got.result.map((r) => r.title)), got.batchGets], [['a', '人が題名だけを書いた行'], 1]);
  assert.deepEqual(plain(app.open().TASK.readBy('title', '人が題名だけを書いた行').map((r) => r._row)), [3], 'ID の無い行も見つかる');
});

test('どの形・どの列・どの条件でも、全部を読んで絞ったときと、中身も順も同じ', () => {
  for (const name of ['SAMPLE_DB', 'SAMPLE_PARTITIONED_DB', 'SAMPLE_INDEXED_DB', 'SAMPLE_PARTITIONED_INDEXED_DB']) {
    const app = rboot(name);
    app.open().WORK_LOG.insertMany(Array.from({ length: 240 }, (_, i) => ({
      id: `w${i}`, recorder: `r${(i * 7) % 5}`, name: `n${(i * 13) % 37}`, start: at(2024 + (i % 3), 1 + (i % 12), 1 + (i % 9)), excluded: i % 3 === 0,
      importedRow: i % 11,
    })), 'u');
    const o = app.open().WORK_LOG;
    for (const i of [3, 50, 77]) o.deleteById(`w${i}`);
    o.update('w10', { start: at(2026, 12, 9), name: 'n1' });   // 区画を移る（区画の表）
    const all = app.open().WORK_LOG.readAll();
    const same = (a, b) => (a instanceof Date ? a.getTime() === b.getTime() : a === b);
    for (const by of [{ name: 'n1' }, { recorder: 'r2' }, { id: ['w10', 'w3', 'w239'] }, { name: ['n1', 'n5'], excluded: false },
      { excluded: true, recorder: ['r0', 'r4'] }, { start: at(2025, 2, 2), importedRow: [1, 2, 3, 4] }, { start: [at(2024, 1, 1), at(2026, 12, 9)] },
      { version: 2 }, { deleted: true }, { deleted: false, name: 'n9' }, { createdBy: 'u' }]) {
      const expected = all.filter((r) => Object.entries(by).every(([k, v]) => [v].flat().some((x) => same(x, r[k]))));
      assert.deepEqual(plain(app.open().WORK_LOG.readBy(by)), plain(expected), `${name} ${JSON.stringify(by)}`);
    }
  }
});
