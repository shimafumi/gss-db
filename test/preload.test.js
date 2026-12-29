/**
 * preload の行の指定（{ table, id, rowHint, partitionHint }。src/gssdb/preload.js）: 読む範囲・回数・手がかりが外れたときの探し直し・
 * 一部の行を全部と取り違えないこと・書いたあとに古い行を返さないこと。
 * 架空の定義（test/fixtures/sampleDb.js）で、サブタスクの taskId に、親の行（タスクか作業記録）の ID を入れて使う。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

const SHAPES = { plain: 'SAMPLE_DB', partition: 'SAMPLE_PARTITIONED_DB', index: 'SAMPLE_INDEXED_DB', both: 'SAMPLE_PARTITIONED_INDEXED_DB' };
const at = (y, m, d) => new Date(y, m - 1, d, 9);

/** 20 件のタスク（t0〜t19。シートの 2 行目から）と、1 件ずつのサブタスク（s0〜s19） */
function setup() {
  const app = boot();
  const ids = Array.from({ length: 20 }, (_, i) => i);
  app.t.TASK.insertMany(ids.map((i) => ({ id: `t${i}`, title: `タスク${i}`, archived: i === 9 })));
  app.t.SUBTASK.insertMany(ids.map((i) => ({ id: `s${i}`, taskId: `t${i}`, name: `サブタスク${i}` })));
  return app;
}

/** fn の結果と、読んだ範囲（回ごと。失敗した回も）・書いた回数 */
function watch(app, fn) {
  const from = app.sheetsApi.calls.length;
  const result = fn();
  const calls = plain(app.sheetsApi.calls.slice(from).map(({ method, ranges }) => ({ method, ranges })));
  return { result, reads: calls.filter((x) => x.method === 'batchGet').map((x) => x.ranges), writes: calls.filter((x) => x.method !== 'batchGet').length };
}

/** サブタスク s{n} を直し、guard の中で親を get した結果を返す */
function saveWithParent(app, t, n, spec, parentId = spec.id) {
  let parent;
  const w = watch(app, () => t.SUBTASK.update(`s${n}`, { pic: '山田' }, {
    rowHint: n + 2, preload: [spec], guard: () => { parent = t.TASK.get(parentId); },
  }));
  assert.equal(w.result.ok, true);
  return { ...w, parent };
}

test('行番号が合えば、書く行・見出しと同じ 1 回で親の行だけを読み、guard の中の get は通信しない', () => {
  const app = setup();
  const t = app.fresh();
  const { reads, writes, parent } = saveWithParent(app, t, 3, { table: t.TASK, id: 't3', rowHint: 5 });
  assert.deepEqual(reads, [["'subtasks'!1:1", "'subtasks'!5:5", "'tasks'!1:1", "'tasks'!5:5"]]);
  assert.equal(writes, 1);
  assert.deepEqual([parent.id, parent.title, parent._row], ['t3', 'タスク3', 5]);
  const del = watch(app, () => { const f = app.fresh(); return f.SUBTASK.deleteById('s4', { rowHint: 6, preload: [{ table: f.TASK, id: 't4', rowHint: 6 }], guard: () => assert.equal(f.TASK.get('t4').title, 'タスク4') }); });
  assert.deepEqual([del.result.ok, del.reads.length, del.writes], [true, 1, 1]);
});

test('親がアーカイブ済みなら guard で止まり、何も書かない', () => {
  const app = setup();
  const t = app.fresh();
  const guard = (current) => { if (t.TASK.get(current.taskId).archived) throw new Error('アーカイブ済み'); };
  const { reads, writes } = watch(app, () => assert.throws(() => t.SUBTASK.update('s9', { pic: '山田' }, {
    rowHint: 11, preload: [{ table: t.TASK, id: 't9', rowHint: 11 }], guard }), /アーカイブ済み/));
  assert.deepEqual([reads.length, writes], [1, 0]);
  assert.equal(app.fresh().SUBTASK.get('s9').version, 1);
});

test('ID が合わない・rowHint が無い・シートの行数より下なら、ID で探し直して正しい行を返す（全体は読まない）', () => {
  const app = setup();
  app.sheet('tasks').maxRows = 100;
  for (const [label, rowHint, calls] of [['ID が合わない', 6, 3], ['無い', undefined, 3], ['行数より下', 500, 4]]) {
    const t = app.fresh();
    const { reads, writes, parent } = saveWithParent(app, t, 3, { table: t.TASK, id: 't3', rowHint });
    assert.deepEqual([parent.id, parent._row, reads.length, writes], ['t3', 5, calls, 1], label);
    assert.ok(!reads.flat().includes("'tasks'"), label);
  }
});

test('書く行の rowHint が行数より下でも、書く行・親の行とも正しい', () => {
  const app = setup();
  app.sheet('subtasks').maxRows = 100;
  app.sheet('tasks').maxRows = 100;
  for (const parentRow of [5, 500]) {
    const t = app.fresh();
    let parent;
    const res = t.SUBTASK.update('s3', { pic: '佐藤' }, { rowHint: 500, preload: [{ table: t.TASK, id: 't3', rowHint: parentRow }], guard: () => { parent = t.TASK.get('t3'); } });
    assert.deepEqual([res.record.id, parent.id], ['s3', 't3']);
  }
});

test('削除の行・無い ID・空の ID は null。null と分かった ID は、get で読み直さない', () => {
  const app = setup();
  app.fresh().TASK.deleteById('t3');
  for (const spec of [{ id: 't3', rowHint: 5 }, { id: 'none', rowHint: 5 }, { id: 'none' }, { id: null }]) {
    const t = app.fresh();
    let inGuard;
    t.SUBTASK.update('s3', { pic: '山田' }, { rowHint: 5, preload: [{ table: t.TASK, ...spec }],
      guard: () => { inGuard = watch(app, () => t.TASK.get(spec.id)); } });
    assert.deepEqual([inGuard.result, inGuard.reads.length], [null, 0], JSON.stringify(spec));
  }
});

test('指定していない ID の get は、今と同じく全部を読む', () => {
  const app = setup();
  const t = app.fresh();
  const { reads, parent } = saveWithParent(app, t, 3, { table: t.TASK, id: 't3', rowHint: 5 }, 't7');
  assert.equal(parent.title, 'タスク7');
  assert.deepEqual(reads.slice(1), [["'tasks'"]]);
});

test('updateMany: 同じ表の行をいくつも指定できる。外れた行だけをまとめて探す', () => {
  const app = setup();
  const run = (hints) => {
    const t = app.fresh();
    const seen = [];
    const w = watch(app, () => t.SUBTASK.updateMany([1, 2, 3, 9].map((n) => ({ id: `s${n}`, changes: { pic: '山田' }, rowHint: n + 2 })), 'u', {
      preload: [1, 2, 3, 9, 3].map((n) => ({ table: t.TASK, id: `t${n}`, rowHint: hints(n) })),
      guard: (current) => { const parent = t.TASK.get(current.taskId); seen.push(parent.title); return parent.archived ? 'アーカイブ済み' : ''; },
    }));
    assert.deepEqual(seen, ['タスク1', 'タスク2', 'タスク3', 'タスク9']);
    assert.deepEqual(plain(w.result.map((r) => r.rejected || r.ok)), [true, true, true, 'アーカイブ済み']);
    return w;
  };
  assert.deepEqual([run((n) => n + 2).reads.length, run((n) => n + 2).writes], [1, 1]);
  const missed = run((n) => (n >= 3 ? 2 : n + 2));
  assert.equal(missed.reads.length, 3);
  assert.deepEqual(missed.reads[2], ["'tasks'!5:5", "'tasks'!11:11"]);
});

test('一部の行だけを読んだ表を、全部読んだと扱わない（readAll・readRange・readColumns・gssdbWriteBatch_）', () => {
  const after = {
    readAll: (t) => t.TASK.readAll().length,
    readRange: (t) => t.TASK.readRange('title').length,
    readColumns: (t) => t.TASK.readColumns(['title']).length,
    writeBatch: (t, app) => app.c.gssdbWriteBatch_([{ table: t.TASK, updates: [{ id: 't15', changes: { note: 'x' }, expectedVersion: 1 }] }], 'u').updated[0].length,
  };
  for (const [name, fn] of Object.entries(after)) {
    const app = setup();
    const t = app.fresh();
    saveWithParent(app, t, 3, { table: t.TASK, id: 't3', rowHint: 5 });
    assert.equal(fn(t, app), name === 'writeBatch' ? 1 : 20, name);
  }
});

test('その表に書いたあとの get は、書く前の古い行を返さない', () => {
  const writes = {
    update: (t) => t.TASK.update('t3', { title: '新' }),
    updateMany: (t) => t.TASK.updateMany([{ id: 't3', changes: { title: '新' } }]),
    writeBatch: (t, app) => app.c.gssdbWriteBatch_([{ table: t.TASK, updates: [{ id: 't3', changes: { title: '新' } }] }], 'u'),
    replaceAll: (t) => t.TASK.replaceAll([{ id: 't3', title: '新' }]),
    deleteById: (t) => t.TASK.deleteById('t3'),
    deleteRecords: (t, app) => app.c.gssdbDeleteRecords_([{ table: t.TASK, records: [t.TASK.get('t3')] }]),
  };
  for (const [name, write] of Object.entries(writes)) {
    const app = setup();
    const t = app.fresh();
    saveWithParent(app, t, 3, { table: t.TASK, id: 't3', rowHint: 5 });
    write(t, app);
    const got = t.TASK.get('t3');
    assert.equal(got && got.title, name.startsWith('delete') ? null : '新', name);
  }
  const app = setup();
  const t = app.fresh();
  saveWithParent(app, t, 3, { table: t.TASK, id: 'new' });
  t.TASK.insertMany([{ id: 'new', title: '足した' }]);
  assert.equal(t.TASK.get('new').title, '足した', '無いと分かっていた ID を足したとき');
});

test('書く表と同じ表の行も指定できる', () => {
  const app = setup();
  const t = app.fresh();
  let other;
  const w = watch(app, () => t.TASK.update('t1', { title: '新' }, { rowHint: 3, preload: [{ table: t.TASK, id: 't2', rowHint: 4 }, { table: t.TASK, id: 't1', rowHint: 3 }],
    guard: () => { other = t.TASK.get('t2'); } }));
  assert.deepEqual([other.title, w.reads.length, t.TASK.get('t1').title], ['タスク2', 1, '新']);
});

test('全部を読んだ表の行は読み直さない。全部を読む表と混ぜられる。もう読んだ行も読み直さない', () => {
  const app = setup();
  const loaded = app.fresh();
  loaded.TASK.readAll();
  assert.deepEqual(saveWithParent(app, loaded, 3, { table: loaded.TASK, id: 't3', rowHint: 5 }).reads, [["'subtasks'!1:1", "'subtasks'!5:5"]]);

  const t = app.fresh();
  const mixed = watch(app, () => t.SUBTASK.update('s3', { pic: 'x' }, { rowHint: 5, preload: [t.DAY_NOTE, { table: t.TASK, id: 't3', rowHint: 5 }],
    guard: () => { assert.equal(t.TASK.get('t3').title, 'タスク3'); assert.equal(t.DAY_NOTE.readAll().length, 0); } }));
  assert.deepEqual(mixed.reads, [["'subtasks'!1:1", "'subtasks'!5:5", "'day_notes'", "'tasks'!1:1", "'tasks'!5:5"]]);
  assert.deepEqual(saveWithParent(app, t, 3, { table: t.TASK, id: 't3', rowHint: 5 }).reads, [["'subtasks'!5:5"]]);

  const both = app.fresh();
  const same = watch(app, () => both.SUBTASK.update('s3', { pic: 'x' }, { rowHint: 5, preload: [both.TASK, { table: both.TASK, id: 't3', rowHint: 5 }] }));
  assert.deepEqual(same.reads, [["'subtasks'!1:1", "'subtasks'!5:5", "'tasks'"]], '同じ表を全部読むなら、行は別に読まない');
});

test('preload の間違い（表でないもの・versioned でない表の行・readRange の行の指定）は、書く前に Error', () => {
  const app = setup();
  const t = app.fresh();
  const save = (preload) => () => t.SUBTASK.update('s3', { pic: 'x' }, { rowHint: 5, preload });
  assert.throws(save([undefined]), /preload には/);
  assert.throws(save([{ id: 't3' }]), /preload には/);
  assert.throws(save([{ table: t.PERSON, id: 'x' }]), /versioned の表だけ/);
  for (const table of [t.SUBTASK, app.c.gssdbOpen_(app.gas.get('SAMPLE_PARTITIONED_DB')).WORK_LOG]) {
    assert.throws(() => table.readRange('name', { preload: [{ table: t.TASK, id: 't3' }] }), /行の指定を渡せません/);
  }
  assert.equal(app.fresh().SUBTASK.get('s3').version, 1);
});

/** 親が作業記録（4 つの形・uuid か連番）。2025-11〜2026-04 の月ごとに 5 行。サブタスクは 1 行 */
function parents(shape, generate) {
  const app = boot({ prepare: false });
  const base = app.gas.get(SHAPES[shape]);
  const def = { ...base, tables: { ...base.tables, WORK_LOG: { ...base.tables.WORK_LOG, system: { id: { generate } } } } };
  app.c.gssdbPrepareDb_(def);
  const open = () => app.c.gssdbOpen_(def);
  for (const [y, m] of [[2025, 11], [2025, 12], [2026, 1], [2026, 2], [2026, 3], [2026, 4]]) {
    open().WORK_LOG.insertMany([1, 2, 3, 4, 5].map((d) => ({ name: `${m}-${d}`, start: at(y, m, d) })), 'tester');
  }
  open().SUBTASK.insertMany([{ id: 's', name: 's' }]);
  const rows = plain(open().WORK_LOG.readAll().map(({ id, name, _row, _partition }) => ({ id, name, _row, _partition })));
  const save = (id, hints = {}) => {
    const t = open();
    let parent;
    let inGuard;
    const w = watch(app, () => t.SUBTASK.update('s', { pic: 'x' }, { rowHint: 2, preload: [{ table: t.WORK_LOG, id, ...hints }],
      guard: () => { inGuard = watch(app, () => { parent = t.WORK_LOG.get(id); }).reads.length; } }));
    assert.equal(inGuard, 0, 'guard の中の get は通信しない');
    return { ...w, parent, t };
  };
  return { open, rows, save };
}

for (const shape of Object.keys(SHAPES)) {
  for (const generate of ['uuid', 'sequential']) {
    test(`表の形によらず同じ結果（${shape}・${generate}）: 合う手がかりは 1 回、外れたら探し直し、あとの readAll は全部を返す`, () => {
      const { open, rows, save } = parents(shape, generate);
      const target = rows.find((r) => r.name === '3-2');
      const other = rows.find((r) => r.name === '4-4');
      const hit = save(target.id, { rowHint: target._row, partitionHint: target._partition });
      assert.deepEqual([hit.parent.name, hit.parent._row, hit.parent._partition, hit.reads.length], ['3-2', target._row, target._partition, 1]);
      assert.ok(!hit.reads.flat().some((r) => /^'work_logs[^!]*$/.test(r)), '全体を読まない');
      assert.equal(hit.t.WORK_LOG.readAll().length, 30);
      assert.equal(save(String(target.id), { rowHint: target._row }).parent.name, '3-2', '区画のキーが無い・文字の ID');

      for (const hints of [{}, { rowHint: other._row, partitionHint: other._partition }, { rowHint: 5000 }, { rowHint: 5000, partitionHint: '1999' }]) {
        const missed = save(target.id, hints);
        assert.deepEqual([missed.parent.name, missed.parent._row, missed.writes], ['3-2', target._row, 1], JSON.stringify(hints));
        assert.ok(missed.reads.length <= 4, `${JSON.stringify(hints)}: ${missed.reads.length} 回`);
        assert.ok(!missed.reads.flat().some((r) => /^'work_logs[^!]*$/.test(r)));
      }

      // 区画の表なら、別の区画に移る（前の区画には削除の行が残る）
      open().WORK_LOG.update(target.id, { start: at(2025, 12, 20) });
      const moved = save(target.id, { rowHint: target._row, partitionHint: target._partition });
      assert.deepEqual([moved.parent.name, moved.parent.start.getMonth()], ['3-2', 11]);

      open().WORK_LOG.deleteById(target.id);
      assert.equal(save(target.id, { rowHint: target._row, partitionHint: target._partition }).parent, null);
      assert.equal(save(generate === 'uuid' ? 'none' : 999, { rowHint: target._row }).parent, null);

      // 書いたあとに古い行を返さない（どの区画に書いても）
      const { t } = save(other.id, { rowHint: other._row, partitionHint: other._partition });
      t.WORK_LOG.update(other.id, { name: '新', start: at(2025, 11, 20) });
      assert.equal(t.WORK_LOG.get(other.id).name, '新');
    });
  }
}
