/**
 * 表の読み書き（table.js・write.js・lock.js）とDB の準備（setup.js）。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

test('DB の準備: 定義の表のシートを作り、見出しを書いて 1 行目を固定する。初期値は空の表にだけ書く', () => {
  const { sheet, t, gas } = boot();
  const def = gas.get('SAMPLE_DB');
  for (const table of Object.values(def.tables)) {
    const names = plain(table.columns.map((c) => c.name));
    assert.deepEqual(plain(sheet(table.sheetName).dump()[0]),
      table.versioned ? ['id', ...names, 'version', 'deleted'] : [...names, 'deleted'], table.sheetName);
    assert.equal(sheet(table.sheetName).frozenRows, 1);
  }
  assert.deepEqual(plain(t.TEMPLATE.readAll().map((x) => [x.template, x.order, x.name])),
    [['不具合修正', 1, '調査'], ['不具合修正', 2, '修正'], ['不具合修正', 3, 'レビュー']]);
  assert.equal(t.TASK.readAll().length, 0);
});

test('DB の準備: 何度実行しても同じ。足りない列だけ右端に足し、既存のデータは変えない。初期値は二重に書かない', () => {
  const { sheet, c } = boot();
  const taskSheet = sheet('tasks');
  taskSheet.setCell(1, plain(taskSheet.dump()[0]).indexOf('link') + 1, '');   // link の見出しを消した状態
  taskSheet.setCell(2, 1, 'x');
  const results = plain(c.prepareDb_());
  assert.ok(results.some((r) => /tasks: 作成済み（列を追加: link）/.test(r)), results.join('\n'));
  assert.equal(taskSheet.getRange(1, taskSheet.getLastColumn()).getValues()[0][0], 'link');
  assert.equal(taskSheet.getRange(2, 1).getValues()[0][0], 'x');
  assert.ok(!results.some((r) => /初期値/.test(r)), results.join('\n'));
  assert.equal(c.tables_().TEMPLATE.readAll().length, 3, '初期値は二重に書かない');
});

test('DB の準備: 作成者の列が無い今のシートには、右端に足す（今ある行の作成者は空）', () => {
  const { t, sheet, c } = boot();
  t.SUBTASK.insertMany([{ taskId: 't1', name: '作業', sortOrder: 1 }], 'yamada');
  const s = sheet('subtasks');
  const rows = s.dump();
  const col = rows[0].indexOf('created_by');
  s.setRows(rows.map((r) => r.filter((_, i) => i !== col)));
  s.cells.forEach((_, k) => { if (Number(k.split(',')[1]) === rows[0].length) s.cells.delete(k); });
  assert.throws(() => c.tables_().SUBTASK.readAll(), /列がありません: created_by。DB の準備/);
  const results = plain(c.prepareDb_());
  assert.ok(results.includes('subtasks: 作成済み（列を追加: created_by）'), results.join('\n'));
  const [w] = c.tables_().SUBTASK.readAll();
  assert.equal(w.name, '作業');
  assert.equal(w.createdBy, null);
});

test('DB の準備: 日付の列（使う側の型で like が date のものも）に表示形式を付ける', () => {
  const { sheet, gas } = boot();
  const def = gas.get('SAMPLE_DB.tables.SUBTASK');
  const s = sheet('subtasks');
  const colOf = (key) => s.dump()[0].indexOf(def.columns.find((c) => c.key === key).name) + 1;
  assert.equal(s.columnFormats.get(colOf('dueDate')), 'yyyy/mm/dd', '使う側の型 dueDate（like: date）');
  assert.equal(s.columnFormats.get(colOf('actualStart')), 'yyyy/mm/dd');
  assert.equal(s.columnFormats.get(colOf('createdAt')), 'yyyy/mm/dd hh:mm:ss');
  assert.equal(s.columnFormats.get(colOf('name')), undefined, '日付でない列には付けない');
});

test('追加と読み込み: ID・版・作成日時・作成者・更新者を付け、型をそろえて読む', () => {
  const { t } = boot();
  const [inserted] = t.TASK.insertMany([{ project: 'プロジェクトA', title: 'タスク1', archived: false, sortOrder: 'i' }], 'yamada');
  assert.match(inserted.id, /^[0-9a-f]{8}-[0-9a-f]{4}-7000-8000-000000000001$/);
  assert.equal(inserted.version, 1);
  assert.equal(inserted._row, 2);
  const [read] = t.TASK.readAll();
  assert.equal(read.title, 'タスク1');
  assert.equal(read.createdBy, 'yamada');
  assert.equal(read.updatedBy, 'yamada');
  assert.equal(read.archived, false);
  assert.equal(read.note, null, '空のセルは null');
  assert.ok(read.createdAt instanceof Date);
});

test('使う側の型: fromCell で空でないセルを読む（空は null）。書くときは like の型と同じ', () => {
  const { t, sheet, fresh } = boot();
  const [a, b, c] = t.TASK.insertMany([{ title: 'a', sortOrder: 3 }, { title: 'b', sortOrder: 'i8' }, { title: 'c' }]);
  const s = sheet('tasks');
  const col = s.dump()[0].indexOf('sort_order') + 1;
  assert.equal(s.getRange(a._row, col).getValues()[0][0], 3, 'セルには値のまま書く');
  const read = fresh().TASK;
  assert.deepEqual([read.get(a.id).sortOrder, read.get(b.id).sortOrder, read.get(c.id).sortOrder], ['n000003', 'i8', null]);
});

test('更新: 版が同じなら書いて版を 1 増やす。違えば書かずに今のレコードを返す', () => {
  const { t } = boot();
  const [w] = t.SUBTASK.insertMany([{ taskId: 't1', name: '作業', progress: 0, sortOrder: 1 }], 'yamada');
  const ok = t.SUBTASK.update(w.id, { progress: 0.5, pic: '山田' }, { expectedVersion: 1, user: 'suzuki' });
  assert.equal(ok.ok, true);
  assert.equal(ok.record.version, 2);
  assert.equal(ok.record.updatedBy, 'suzuki');
  assert.equal(ok.record.createdBy, 'yamada', '作成者は変わらない');
  assert.equal(t.SUBTASK.get(w.id).progress, 0.5);

  const ng = t.SUBTASK.update(w.id, { progress: 1 }, { expectedVersion: 1 });
  assert.equal(ng.ok, false);
  assert.equal(ng.conflict, true);
  assert.equal(ng.record.progress, 0.5);
  assert.equal(t.SUBTASK.get(w.id).progress, 0.5, '書いていない');
});

test('更新: changes に関数を渡すと、読み直した行から変更を決める（update・updateMany。版が違えば呼ばない）', () => {
  const { t } = boot();
  const [a, b] = t.SUBTASK.insertMany([{ taskId: 't1', name: 'a', sortOrder: 1 }, { taskId: 't1', name: 'b', sortOrder: 2 }]);
  const seen = [];
  const mark = (current) => { seen.push(current.name); return { name: `${current.name}!` }; };
  assert.equal(t.SUBTASK.update(a.id, mark, { expectedVersion: 1 }).record.name, 'a!');
  assert.equal(t.SUBTASK.update(a.id, mark, { expectedVersion: 1 }).ok, false);
  const res = t.SUBTASK.updateMany([{ id: a.id, changes: mark, expectedVersion: 2 }, { id: b.id, changes: mark, expectedVersion: 1 }]);
  assert.deepEqual([res[0].ok, res[1].ok], [true, true]);
  assert.deepEqual([t.SUBTASK.get(a.id).name, t.SUBTASK.get(b.id).name, t.SUBTASK.get(b.id).version], ['a!!', 'b!', 2]);
  assert.deepEqual(seen, ['a', 'a!', 'b'], '版が違う行では呼ばない');
});

test('更新: ID・版など（と定義の fixedKeys）は変えられない。行が無ければ GssdbError', () => {
  const { t } = boot();
  const [w] = t.SUBTASK.insertMany([{ taskId: 't1', name: '作業', sortOrder: 1 }]);
  assert.throws(() => t.SUBTASK.update(w.id, { version: 9 }), /更新できません/);
  assert.throws(() => t.SUBTASK.update(w.id, { createdBy: 'x' }), /更新できません/);
  assert.throws(() => t.SUBTASK.update(w.id, { importedRow: 3 }), /更新できません/, '定義の fixedKeys');
  assert.throws(() => t.SUBTASK.update(w.id, { _width: 3 }), /更新できません/);
  assert.throws(() => t.SUBTASK.update(w.id, { unknown: 1 }), /更新できません/, '定義に無い項目');
  assert.throws(() => t.SUBTASK.update('none', { name: 'x' }), (e) => e.name === 'GssdbError' && /見つかりません/.test(e.message));
});

test('onInsert・onUpdate・onDelete: 定義に無ければ、ID・版・削除の列のほかは書かない（作成日時などの列も、使う側の値のまま）', () => {
  const { c, gas } = boot();
  const sample = gas.get('SAMPLE_DB');
  const { onInsert, onUpdate, onDelete, ...bare } = sample.tables.SUBTASK;
  const t = c.gssdbOpen_({ ...sample, tables: { SUBTASK: bare }, fixedKeys: [] }).SUBTASK;
  const [w] = t.insertMany([{ taskId: 't1', name: 'a', createdBy: '手で' }], 'yamada');
  assert.deepEqual(plain([w.version, w.createdBy, w.createdAt, w.updatedBy, w.updatedAt]), [1, '手で', null, null, null]);
  const u = t.update(w.id, { name: 'b', updatedBy: 'suzuki' }, { user: 'sato' }).record;
  assert.deepEqual(plain([u.version, u.createdBy, u.updatedBy]), [2, '手で', 'suzuki'], 'fixedKeys に無ければ changes で書ける');
  const d = t.deleteById(w.id, { user: 'sato' }).record;
  assert.deepEqual(plain([d.deleted, d.version, d.updatedBy]), [true, 3, 'suzuki']);
});

test('onInsert・onUpdate・onDelete: 受け取るもの（ID・版を付けた行、変更を重ねた行と読み直した行、user と now）と、書けない列', () => {
  const { c, gas } = boot();
  const sample = gas.get('SAMPLE_DB');
  const calls = [];
  const def = (hooks) => ({ ...sample, tables: { SUBTASK: { ...sample.tables.SUBTASK, ...hooks } } });
  const t = c.gssdbOpen_(def({
    onInsert: (record, ctx) => { calls.push(['insert', record.id, record.version, record.name, ctx.user, ctx.now]); return { createdBy: `+${ctx.user}` }; },
    onUpdate: (next, current, ctx) => { calls.push(['update', next.version, next.name, current.name, ctx.user]); return { updatedBy: `~${ctx.user}` }; },
    onDelete: (current, ctx) => { calls.push(['delete', current.version, ctx.user]); return undefined; },
  })).SUBTASK;
  const [w] = t.insertMany([{ taskId: 't1', name: 'a' }]);
  assert.equal(w.createdBy, '+', 'user を渡さなければ ""');
  assert.equal(t.update(w.id, { name: 'b' }, { user: 'suzuki' }).record.updatedBy, '~suzuki');
  const now = new Date(2026, 11, 24, 9, 30, 0);
  const res = c.gssdbWriteBatch_([{ table: t, inserts: [{ id: 'n1', taskId: 't1', name: 'n' }], updates: [{ id: w.id, changes: { name: 'c' } }] }], 'sato', { now });
  assert.deepEqual(plain([res.inserted[0][0].createdBy, res.updated[0][0].updatedBy]), ['+sato', '~sato']);
  assert.equal(t.deleteById('n1', { user: 'ito' }).record.updatedBy, null, 'onDelete が何も返さなければ、削除の列と版だけ');
  assert.deepEqual(plain(calls.map((x) => x.map((v) => (v instanceof Date ? 'Date' : v)))), [
    ['insert', w.id, 1, 'a', '', 'Date'],
    ['update', 2, 'b', 'a', 'suzuki'],
    ['update', 3, 'c', 'b', 'sato'],
    ['insert', 'n1', 1, 'n', 'sato', 'Date'],
    ['delete', 1, 'ito'],
  ]);
  assert.equal(calls[3][5].getTime(), now.getTime(), 'gssdbWriteBatch_ は渡した now');

  for (const key of ['id', 'version', 'deleted', 'unknown']) {
    const bad = c.gssdbOpen_(def({ onUpdate: () => ({ [key]: 1 }) })).SUBTASK;
    assert.throws(() => bad.update(w.id, { name: 'x' }), new RegExp(`onUpdate が返した項目「${key}」は書けません`), key);
  }
  const fixed = c.gssdbOpen_(def({ onUpdate: () => ({ createdBy: '直した' }) })).SUBTASK;
  assert.equal(fixed.update(w.id, { name: 'x' }).record.createdBy, '直した', 'fixedKeys の列も書ける');
});

test('更新: 人が右端に足した列（定義に無い列）の値は消さない', () => {
  const { t, sheet } = boot();
  const [w] = t.SUBTASK.insertMany([{ taskId: 't1', name: '作業', sortOrder: 1 }]);
  const s = sheet('subtasks');
  const extraCol = s.getLastColumn() + 1;
  s.setCell(1, extraCol, 'memo');
  s.setCell(2, extraCol, '残す');
  t.SUBTASK.update(w.id, { name: 'サブタスク（改）' });
  assert.equal(s.getRange(2, extraCol).getValues()[0][0], '残す');
});

test('列は見出しの名前で引くので、シートの列の並びを変えても読み書きできる', () => {
  const { t, sheet } = boot();
  t.PROJECT.insertMany([{ name: 'プロジェクトA', sortOrder: 1, active: true }]);
  const s = sheet('projects');
  s.setRows([['active', 'name', 'sort_order', 'end_date', 'start_date'], [true, 'プロジェクトA', 1, '', '']]);
  assert.deepEqual(plain(t.PROJECT.readAll().map(({ name, sortOrder, active }) => ({ name, sortOrder, active }))), [{ name: 'プロジェクトA', sortOrder: 1, active: true }]);
});

test('見出しが足りないシートは、DB の準備を案内する', () => {
  const { t, sheet } = boot();
  sheet('subtasks').setCell(1, 2, '');
  assert.throws(() => t.SUBTASK.readAll(), (e) => e.name === 'GssdbError' && /列がありません: task_id。DB の準備/.test(e.message));
});

test('全件の書き換え: 古いデータを消して書き、ID が無ければ採番して版を 1 にする', () => {
  const { t } = boot();
  t.TASK.insertMany([{ title: '古い', sortOrder: 1 }, { title: '古い2', sortOrder: 2 }]);
  t.TASK.replaceAll([{ id: 'keep', title: '新しい', archived: true, sortOrder: 1 }], '移行');
  const all = t.TASK.readAll();
  assert.deepEqual(plain(all.map((r) => [r.id, r.title, r.archived, r.version, r.createdBy, r.updatedBy])), [['keep', '新しい', true, 1, '移行', '移行']]);
});

test('書き込みは Sheets API の RAW: 日付は通し番号で書き、文字列は数式や数値として解釈させない', () => {
  const { t, sheet, sheetsApi } = boot();
  const [w] = t.SUBTASK.insertMany([{ taskId: 't1', name: '=1+1', note: '0123', dueDate: new Date(2026, 11, 10), sortOrder: 1 }]);
  const s = sheet('subtasks');
  const cell = (key) => s.getRange(w._row, s.dump()[0].indexOf(key) + 1).getValues()[0][0];
  assert.equal(cell('name'), '=1+1');
  assert.equal(cell('note'), '0123');
  assert.equal(cell('due_date'), 46366, '2026/12/10 の通し番号');
  assert.ok(sheetsApi.calls.filter((x) => ['append', 'update'].includes(x.method)).every((x) => x.valueInputOption === 'RAW'));
  const read = t.SUBTASK.get(w.id);
  assert.equal(read.dueDate.getTime(), new Date(2026, 11, 10).getTime(), '日付に戻して返す');
});

test('日付の列: シートの日付でない値（TBD など）は空として読み、行を保存するとセルも空になる', () => {
  const { t, sheet } = boot();
  const [w] = t.SUBTASK.insertMany([{ taskId: 't1', name: '作業', dueDate: new Date(2026, 11, 10), sortOrder: 1 }]);
  const s = sheet('subtasks');
  const col = s.dump()[0].indexOf('due_date') + 1;
  const cell = () => s.getRange(w._row, col).getValues()[0][0];
  for (const text of ['TBD', 'tbd', '未定']) {
    s.getRange(w._row, col).setValues([[text]]);
    t.SUBTASK.clearCache();
    assert.equal(t.SUBTASK.get(w.id).dueDate, null, text);
  }
  t.SUBTASK.update(w.id, { name: 'サブタスク2' }, { rowHint: w._row });
  assert.equal(cell(), '');
});

test('追加: A 列（1 行目）に見出しが無い表には書かない（Sheets API が追加の位置を A 列から決めるため）', () => {
  const { t, sheet } = boot();
  const s = sheet('subtasks');
  const header = s.dump()[0];
  s.setRows([[''].concat(header)]);
  assert.throws(() => t.SUBTASK.insertMany([{ taskId: 't1', name: '作業', sortOrder: 1 }]),
    (e) => e.name === 'GssdbError' && /A 列（1 行目）に見出しがありません/.test(e.message));
  assert.equal(s.getLastRow(), 1, '書いていない');
});

test('更新: 行番号が無いときは、見出しと ID 列から行を探す。行番号が古ければ ID 列から探し直す', () => {
  const { t, fresh } = boot();
  const [a, b] = t.SUBTASK.insertMany([{ taskId: 't1', name: 'a', sortOrder: 1 }, { taskId: 't1', name: 'b', sortOrder: 2 }]);
  assert.equal(fresh().SUBTASK.update(a.id, { name: 'a2' }).record.name, 'a2', '見出しを読んでいない新しいインスタンス');
  assert.equal(fresh().SUBTASK.update(b.id, { name: 'b2' }, { rowHint: a._row }).record._row, b._row);
  assert.deepEqual(plain(fresh().SUBTASK.readAll().map((w) => w.name)), ['a2', 'b2']);
});

test('いくつかの列だけを読む（readColumns）: 列だけを 1 回で読み、空の行は飛ばす。readAll 済みなら読まない', () => {
  const { t, fresh, count, sheet } = boot();
  t.SUBTASK.insertMany([{ taskId: 't1', name: 'a', sortOrder: 1 }, { taskId: 'x', name: 'x' }, { taskId: 't2', name: 'b', sortOrder: 2 }]);
  const s = sheet('subtasks');
  [...s.cells.keys()].filter((k) => k.startsWith('3,')).forEach((k) => s.cells.delete(k));   // 3 行目を空にした
  const table = fresh().SUBTASK;
  table.readColumns(['id']);   // 見出しを読んでおく
  const { result, batchGets } = count(() => table.readColumns(['taskId', 'sortOrder']));
  assert.equal(batchGets, 1);
  assert.deepEqual(plain(result), [{ _row: 2, taskId: 't1', sortOrder: 'n000001' }, { _row: 4, taskId: 't2', sortOrder: 'n000002' }]);
  assert.throws(() => table.readColumns(['nothing']), /項目「nothing」は表「subtasks」にありません/);
  table.readAll();
  assert.equal(count(() => table.readColumns(['taskId'])).batchGets, 0);
});

/** シートの、ある行の見出しごとの値 */
const rowByHeader = (s, row) => {
  const [header] = s.dump();
  return Object.fromEntries(header.map((h, i) => [h, s.getRange(row, i + 1).getValues()[0][0]]));
};

test('削除（deleteById）: 行は消さず、削除の列を true にして版を上げ、onDelete の値を書く。版が違えば削除しない', () => {
  const { t, fresh, sheet, sheetsApi } = boot();
  const [a, b] = t.SUBTASK.insertMany([{ taskId: 't1', name: 'a', sortOrder: 1 }, { taskId: 't1', name: 'b', sortOrder: 2 }], 'yamada');
  t.SUBTASK.readAll();
  assert.equal(t.SUBTASK.deleteById(a.id, { expectedVersion: 2 }).conflict, true);
  const res = t.SUBTASK.deleteById(a.id, { expectedVersion: 1, user: 'suzuki' });
  assert.deepEqual(plain([res.ok, res.record.id, res.record.deleted, res.record.version, res.record.updatedBy]), [true, a.id, true, 2, 'suzuki']);
  assert.ok(!sheetsApi.calls.some((x) => x.method === 'batchUpdate'), '行を消すリクエストは送らない');
  const row = rowByHeader(sheet('subtasks'), a._row);
  assert.deepEqual([row['id'], row['deleted'], row['version'], row['created_by'], row['updated_by']], [a.id, true, 2, 'yamada', 'suzuki'], '行は残る');
  assert.deepEqual(plain(t.SUBTASK.readAll().map((w) => w.id)), [b.id], '手元の読んだ内容からも除く');
  assert.equal(t.SUBTASK.get(b.id)._row, b._row, '下の行の行番号は変わらない');
  const f = fresh();
  assert.equal(f.SUBTASK.get(a.id), null, '読み込みに出てこない');
  assert.equal(f.SUBTASK.get(b.id)._row, b._row);
});

test('削除: 消した行は、update・updateMany・deleteById では「見つかりません」（rowHint がその行を指していても）', () => {
  const { t, fresh } = boot();
  const [a, b] = t.SUBTASK.insertMany([{ taskId: 't1', name: 'a', sortOrder: 1 }, { taskId: 't1', name: 'b', sortOrder: 2 }]);
  t.SUBTASK.deleteById(a.id);
  const notFound = (e) => e.name === 'GssdbError' && /見つかりません/.test(e.message);
  assert.throws(() => fresh().SUBTASK.update(a.id, { name: 'x' }), notFound);
  assert.throws(() => fresh().SUBTASK.update(a.id, { name: 'x' }, { rowHint: a._row }), notFound);
  assert.throws(() => fresh().SUBTASK.deleteById(a.id, { rowHint: a._row }), notFound);
  const res = plain(fresh().SUBTASK.updateMany([{ id: a.id, changes: { name: 'x' }, rowHint: a._row }, { id: b.id, changes: { name: 'y' }, rowHint: b._row }]));
  assert.deepEqual(res.map((r) => r.ok || r.notFound), [true, true]);
  assert.deepEqual([res[0].notFound, res[1].ok], [true, true]);
});

test('削除: 同じ ID の行が、削除の行と削除でない行の 2 つあれば、削除でない行を選ぶ', () => {
  const { t, fresh, sheet } = boot();
  t.SUBTASK.replaceAll([{ id: 'w1', taskId: 't1', name: '前', deleted: true }, { id: 'w1', taskId: 't1', name: '今' }]);
  assert.equal(rowByHeader(sheet('subtasks'), 2)['deleted'], true, 'replaceAll は削除の列を値のまま書く');
  assert.deepEqual(plain(fresh().SUBTASK.readAll().map((w) => [w.name, w._row])), [['今', 3]]);
  assert.equal(fresh().SUBTASK.update('w1', { name: '今2' }).record._row, 3, 'ID 列から探すとき');
  assert.equal(fresh().SUBTASK.update('w1', { name: '今3' }, { rowHint: 2 }).record._row, 3, 'rowHint が削除の行を指すとき');
  assert.equal(rowByHeader(sheet('subtasks'), 2)['name'], '前', '削除の行には書かない');
});

test('削除: 見出しより下の最後の 1 行（空の行が無い）も消せる（行を消さないので、シートの行数は変わらない）', () => {
  const { t, fresh, sheet } = boot();
  const [a] = t.SUBTASK.insertMany([{ taskId: 't1', name: 'a', sortOrder: 1 }]);
  const s = sheet('subtasks');
  s.maxRows = s.getLastRow();
  assert.equal(t.SUBTASK.deleteById(a.id, { expectedVersion: 1 }).ok, true);
  assert.equal(fresh().SUBTASK.readAll().length, 0);
  assert.equal(s.getMaxRows(), 2);
});

test('削除の列: 読み込み（readAll・get・gssdbLoad_・readColumns）は削除の行を飛ばす。readColumns は削除の列も同じ 1 回で読む', () => {
  const { t, c, fresh, count, sheet } = boot();
  t.TASK.insertMany([{ id: 'k1', title: 'a' }, { id: 'k2', title: 'b' }, { id: 'k3', title: 'c' }]);
  const s = sheet('tasks');
  s.setCell(3, s.dump()[0].indexOf('deleted') + 1, true);   // 人がシートで印を付けた
  const f = fresh();
  c.gssdbLoad_([f.TASK]);
  assert.deepEqual(plain(f.TASK.readAll().map((x) => x.id)), ['k1', 'k3']);
  assert.equal(f.TASK.get('k2'), null);
  const g = fresh().TASK;
  g.readColumns(['id']);   // 見出しを読んでおく
  const cols = count(() => g.readColumns(['id', 'title']));
  assert.equal(cols.batchGets, 1);
  assert.deepEqual(plain(cols.result), [{ _row: 2, id: 'k1', title: 'a' }, { _row: 4, id: 'k3', title: 'c' }]);
});

test('削除の列: 足す行は false。true の行は足せない', () => {
  const { t } = boot();
  const [a] = t.SUBTASK.insertMany([{ taskId: 't1', name: 'a', deleted: false }]);
  assert.equal(a.deleted, false);
  assert.throws(() => t.SUBTASK.insertMany([{ taskId: 't1', name: 'b', deleted: true }]), /削除の列（deleted）が true の行は足せません/);
  assert.throws(() => t.PERSON.insertMany([{ person: 'x', deleted: true }]), /true の行は足せません/);
});

test('削除の列: 更新（update・updateMany・gssdbWriteBatch_・updateMasterRows）で true にすれば消える（更新日時・更新者も付く）。消した行は戻せない', () => {
  const { t, c, fresh, sheet } = boot();
  const [a, b, d] = t.SUBTASK.insertMany(['a', 'b', 'd'].map((name) => ({ taskId: 't1', name })), 'yamada');
  t.SUBTASK.readAll();
  const res = t.SUBTASK.update(a.id, { deleted: true, name: 'a（消す前に直す）' }, { expectedVersion: 1, user: 'suzuki' });
  assert.deepEqual(plain([res.record.deleted, res.record.version, res.record.updatedBy, res.record.name]), [true, 2, 'suzuki', 'a（消す前に直す）']);
  assert.deepEqual(plain(t.SUBTASK.readAll().map((w) => w.id)), [b.id, d.id], '手元の読んだ内容からも除く');
  assert.equal(rowByHeader(sheet('subtasks'), a._row)['updated_by'], 'suzuki');
  const many = fresh().SUBTASK;
  many.readAll();
  assert.equal(plain(many.updateMany([{ id: b.id, changes: { deleted: true } }], 'suzuki'))[0].ok, true);
  assert.deepEqual(plain(many.readAll().map((w) => w.id)), [d.id]);
  assert.equal(c.gssdbWriteBatch_([{ table: fresh().SUBTASK, updates: [{ id: d.id, changes: { deleted: true }, expectedVersion: 1 }] }], 'suzuki').ok, true);
  assert.equal(fresh().SUBTASK.readAll().length, 0);
  assert.throws(() => fresh().SUBTASK.update(a.id, { deleted: false }, { rowHint: a._row }), (e) => e.name === 'GssdbError' && /見つかりません/.test(e.message),
    '削除の行は探せないので戻せない');

  t.PERSON.insertMany([{ person: '山田' }, { person: '佐藤' }]);
  const p = fresh().PERSON;
  const [yamada] = p.readAll();
  p.updateMasterRows([{ row: yamada._row, changes: { deleted: true } }]);
  assert.deepEqual(plain(p.readAll().map((x) => x.person)), ['佐藤'], '手元の読んだ内容からも除く');
  assert.deepEqual(plain(fresh().PERSON.readAll().map((x) => x.person)), ['佐藤']);
});

test('削除の列: 定義の fixedKeys に deleted を書けば、更新では変えられない', () => {
  const { c, gas, t } = boot();
  const [a] = t.SUBTASK.insertMany([{ taskId: 't1', name: 'a' }]);
  const strict = c.gssdbOpen_({ ...gas.get('SAMPLE_DB'), fixedKeys: ['importedRow', 'deleted'] });
  assert.throws(() => strict.SUBTASK.update(a.id, { deleted: true }), /項目「deleted」は更新できません/);
  assert.equal(strict.SUBTASK.deleteById(a.id).ok, true, 'deleteById では消せる');
});

test('まとめて削除（gssdbDeleteRecords_）: いくつかの表の行を 1 回で消す（論理削除）。versioned の表は版を上げ、onDelete の値を書く', () => {
  const { t, c, fresh, sheet, count } = boot();
  t.TASK.insertMany([{ id: 'k1', title: 'a' }, { id: 'k2', title: 'b' }], 'yamada');
  t.SUBTASK.insertMany([1, 2, 3, 4].map((n) => ({ id: `w${n}`, taskId: n <= 3 ? 'k1' : 'k2', name: `w${n}` })), 'yamada');
  t.PERSON.insertMany([{ person: '山田' }, { person: '佐藤' }]);
  const s = sheet('tasks');
  s.maxRows = s.getLastRow();
  const f = fresh();
  const subtasks = f.SUBTASK.readAll().filter((w) => w.taskId === 'k1');
  const tasks = f.TASK.readAll();
  const persons = f.PERSON.readAll().filter((p) => p.person === '佐藤');
  const now = new Date(2026, 11, 24, 9, 30, 0);
  const { spreadsheetBatchUpdates } = count(() => c.gssdbDeleteRecords_([
    { table: f.SUBTASK, records: subtasks }, { table: f.TASK, records: tasks }, { table: f.PERSON, records: persons }], 'suzuki', { now }));
  assert.equal(spreadsheetBatchUpdates, 1);
  assert.deepEqual(plain(f.SUBTASK.readAll().map((w) => w.id)), ['w4'], '手元の読んだ内容からも除く');
  const g = fresh();
  assert.deepEqual(plain(g.SUBTASK.readAll().map((w) => w.id)), ['w4']);
  assert.equal(g.TASK.readAll().length, 0);
  assert.deepEqual(plain(g.PERSON.readAll().map((p) => p.person)), ['山田']);
  const after = rowByHeader(s, 2);
  assert.deepEqual([after['deleted'], after['version'], after['created_by'], after['updated_by'], after['updated_at']],
    [true, 2, 'yamada', 'suzuki', c.gssdbDateToSerial_(now)], 'onDelete が返した列も書く（時刻は渡した now）');
  assert.equal(s.getMaxRows(), 3, '行は消さない（見出しと 2 行）');
  assert.deepEqual(rowByHeader(sheet('people'), 3), { 'person': '佐藤', 'active': false, 'sort_order': '', 'deleted': true }, 'マスタは削除の列だけ');
  assert.throws(() => c.gssdbDeleteRecords_([{ table: g.SUBTASK, records: [{ id: 'w4' }] }]), /行番号がありません/);
  assert.throws(() => c.gssdbDeleteRecords_([{ table: g.SUBTASK, records: [{ id: 'w4', _row: 5 }] }]), /版がありません/);
});

test('DB の準備: 削除の列が無い今のシートには、右端に足す（今ある行は削除でない）', () => {
  const { t, sheet, c } = boot();
  t.PERSON.insertMany([{ person: '山田', active: true, sortOrder: 1 }]);
  const s = sheet('people');
  const col = s.dump()[0].indexOf('deleted') + 1;
  [...s.cells.keys()].filter((k) => Number(k.split(',')[1]) === col).forEach((k) => s.cells.delete(k));
  c.gssdbClearCache_(c.tables_());
  assert.throws(() => c.tables_().PERSON.readAll(), /列がありません: deleted。DB の準備/);
  const results = plain(c.prepareDb_());
  assert.ok(results.includes('people: 作成済み（列を追加: deleted）'), results.join('\n'));
  assert.deepEqual(plain(c.tables_().PERSON.readAll().map((p) => [p.person, p.deleted])), [['山田', false]]);
});

test('ロック: 取れなければ GssdbError（少し待ってやり直す案内）', () => {
  const { c, lock } = boot();
  lock.available = false;
  assert.throws(() => c.gssdbWithScriptLock_(() => 1), (e) => e.name === 'GssdbError' && /少し待ってから/.test(e.message));
  lock.available = true;
  assert.equal(c.gssdbWithScriptLock_(() => 1), 1);
  assert.deepEqual(lock.calls.slice(-2), ['tryLock', 'release']);
});

test('ロック: 入れ子に呼んだら取り直さずにそのまま実行し、いちばん外側が終わったときに 1 回だけ放す（内側が失敗しても）', () => {
  const { c, lock } = boot({ prepare: false });
  const seen = [];
  const result = c.gssdbWithScriptLock_(() => {
    seen.push([...lock.calls]);
    const inner = c.gssdbWithScriptLock_(() => c.gssdbWithScriptLock_(() => 'inner'));
    assert.throws(() => c.gssdbWithScriptLock_(() => { throw new Error('内側の失敗'); }), /内側の失敗/);
    seen.push([...lock.calls]);
    return inner;
  });
  assert.equal(result, 'inner');
  assert.deepEqual(seen, [['tryLock'], ['tryLock']], '内側では取らない・放さない');
  assert.deepEqual(lock.calls, ['tryLock', 'release']);
  lock.available = false;
  assert.throws(() => c.gssdbWithScriptLock_(() => 1), /少し待ってから/, '外側が終わったあとは、また取りに行く');
  lock.available = true;
  assert.throws(() => c.gssdbWithScriptLock_(() => { throw new Error('外側の失敗'); }), /外側の失敗/);
  assert.equal(c.gssdbWithScriptLock_(() => c.gssdbWithScriptLock_(() => 2)), 2);
  assert.deepEqual(lock.calls.slice(-4), ['tryLock', 'release', 'tryLock', 'release'], '外側が失敗しても深さは戻る');
});

test('ロック: 本人のロックの中からでも、スクリプトのロックを取る', () => {
  const { c, lock, userLock } = boot({ prepare: false });
  assert.equal(c.gssdbWithUserLock_(() => c.gssdbWithScriptLock_(() => 3)), 3);
  assert.deepEqual(lock.calls, ['tryLock', 'release']);
  assert.equal(userLock.calls.length, 2);
});

test('本人のロック: 人ごとのロック（LockService.getUserLock）。取れなければ GssdbError。全員共通のロックは使わない', () => {
  const { c, lock, userLock } = boot({ prepare: false });
  userLock.available = false;
  assert.throws(() => c.gssdbWithUserLock_(() => 1), (e) => e.name === 'GssdbError' && /別のタブの保存が続いています/.test(e.message));
  userLock.available = true;
  assert.equal(c.gssdbWithUserLock_(() => 1), 1);
  assert.deepEqual(userLock.calls.slice(-2), ['tryLock:tester@example.com', 'release:tester@example.com']);
  assert.deepEqual(lock.calls, []);
});

test('まとめて書く（gssdbWriteBatch_）: 2 つの表の追加と更新を spreadsheets.batchUpdate の 1 回で書く。間に人が足した列には触らない', () => {
  const { t, c, sheet, sheetsApi, fresh } = boot();
  const entry = (id, name) => ({ id, recorder: 'tester', name, start: new Date(2026, 11, 17, 9), end: new Date(2026, 11, 17, 10), excluded: false, deleted: false });
  c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry('e1', '設計'), entry('e2', '=1+1')] }], 'tester');
  // name と start の間に、人が列を足した
  const s = sheet('work_logs');
  const rows = s.dump();
  const at = rows[0].indexOf('start');
  s.setRows(rows.map((r, i) => [...r.slice(0, at), i === 0 ? 'memo' : `メモ${i}`, ...r.slice(at)]));
  sheetsApi.calls.length = 0;

  const f = fresh();
  const res = c.gssdbWriteBatch_([
    { table: f.WORK_LOG, inserts: [entry('e3', 'コーディング')], updates: [{ id: 'e1', changes: { name: '設計（改）' }, expectedVersion: 1 }] },
    { table: f.DAY_NOTE, inserts: [{ id: 'd1', recorder: 'tester', date: new Date(2026, 11, 19), kind: '休み' }] },
  ], 'tester');
  assert.equal(res.ok, true);
  assert.deepEqual(plain(sheetsApi.calls.filter((x) => x.method !== 'batchGet').map((x) => x.method)), ['batchUpdate'], '書き込みは 1 回');
  assert.deepEqual(plain(res.updated[0].map((r) => [r.id, r.name, r.version, r.updatedBy])), [['e1', '設計（改）', 2, 'tester']]);
  assert.deepEqual(plain(res.inserted.map((rs) => rs.map((r) => [r.id, r.version]))), [[['e3', 1]], [['d1', 1]]]);

  const read = fresh();
  assert.deepEqual(plain(read.WORK_LOG.readAll().map((r) => [r.id, r.name, r.version])),
    [['e1', '設計（改）', 2], ['e2', '=1+1', 1], ['e3', 'コーディング', 1]], '文字は式として読まれない');
  assert.deepEqual(plain(s.dump().slice(1, 3).map((r) => r[at])), ['メモ1', 'メモ2'], '人が足した列は消さない');
  assert.equal(read.WORK_LOG.get('e3').start.getTime(), new Date(2026, 11, 17, 9).getTime(), '日時は通し番号で書き、日時に戻して読む');
  assert.equal(read.DAY_NOTE.get('d1').kind, '休み');
});

test('まとめて書く（gssdbWriteBatch_）: 1 行でも版が違えば何も書かない。リクエストが失敗しても、どの行も書かれない', () => {
  const { t, c, sheetsApi, fresh } = boot();
  const entry = (id) => ({ id, recorder: 'tester', name: id, start: new Date(2026, 11, 17, 9), end: new Date(2026, 11, 17, 10) });
  c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry('e1'), entry('e2')] }], 'tester');
  const rows = () => plain(fresh().WORK_LOG.readAll().map((r) => [r.id, r.name, r.version]));
  const before = rows();

  const stale = c.gssdbWriteBatch_([{ table: fresh().WORK_LOG, inserts: [entry('e3')],
    updates: [{ id: 'e1', changes: { name: 'x' }, expectedVersion: 1 }, { id: 'e2', changes: { name: 'y' }, expectedVersion: 9 }] }], 'tester');
  assert.deepEqual([stale.ok, stale.conflict, stale.record.id], [false, true, 'e2']);
  assert.deepEqual(rows(), before);

  sheetsApi.failNextBatchUpdate = true;
  assert.throws(() => c.gssdbWriteBatch_([{ table: fresh().WORK_LOG, inserts: [entry('e3')],
    updates: [{ id: 'e1', changes: { name: 'x' }, expectedVersion: 1 }] }], 'tester'), /Sheets API の呼び出しに失敗しました/);
  assert.deepEqual(rows(), before);

  assert.throws(() => c.gssdbWriteBatch_([{ table: fresh().WORK_LOG, inserts: [entry('e1')] }], 'tester'), /すでにあります/);
  assert.throws(() => c.gssdbWriteBatch_([{ table: fresh().PROJECT, inserts: [{ name: 'p' }] }], 'tester'), /versioned の表だけ/);
});

test('まとめて書く（gssdbWriteBatch_）: 消した行の ID で足し直せない（送り直しで生き返らない）。消した行の更新は「見つかりません」', () => {
  const { t, c, fresh } = boot();
  const entry = (id) => ({ id, recorder: 'tester', name: id, start: new Date(2026, 11, 17, 9), end: new Date(2026, 11, 17, 10) });
  c.gssdbWriteBatch_([{ table: t.WORK_LOG, inserts: [entry('e1'), entry('e2')] }], 'tester');
  fresh().WORK_LOG.deleteById('e1');
  assert.throws(() => c.gssdbWriteBatch_([{ table: fresh().WORK_LOG, inserts: [entry('e1')] }], 'tester'), /ID「e1」はすでにあります/);
  const f = fresh();
  f.WORK_LOG.readAll();
  f.WORK_LOG.deleteById('e2');
  assert.throws(() => c.gssdbWriteBatch_([{ table: f.WORK_LOG, inserts: [entry('e2')] }], 'tester'), /ID「e2」はすでにあります/, 'この実行の中で消した ID');
  assert.throws(() => c.gssdbWriteBatch_([{ table: fresh().WORK_LOG, updates: [{ id: 'e1', changes: { name: 'x' } }] }], 'tester'),
    (e) => e.name === 'GssdbError' && /見つかりません/.test(e.message));
  assert.throws(() => c.gssdbWriteBatch_([{ table: fresh().WORK_LOG, inserts: [{ ...entry('e3'), deleted: true }] }], 'tester'), /true の行は足せません/);
  const res = c.gssdbWriteBatch_([{ table: fresh().WORK_LOG, inserts: [{ ...entry('e3'), deleted: false }] }], 'tester');
  assert.equal(res.inserted[0][0].deleted, false);
  assert.deepEqual(plain(fresh().WORK_LOG.readAll().map((r) => r.id)), ['e3']);
});

test('マスタの行の更新（updateMasterRows）: 変える列のセルだけを行番号で書く。versioned の表には使えない', () => {
  const { t, fresh, sheet } = boot();
  t.PERSON.insertMany([{ person: '山田', active: true, sortOrder: 1 }, { person: '佐藤', active: true, sortOrder: 2 }]);
  const s = sheet('people');
  s.setCell(1, 5, 'memo');
  s.setCell(3, 5, '残す');
  const f = fresh();
  const sato = f.PERSON.readAll().find((p) => p.person === '佐藤');
  f.PERSON.updateMasterRows([{ row: sato._row, changes: { active: false } }]);
  assert.equal(f.PERSON.readAll().find((p) => p.person === '佐藤').active, false, '手元のレコードにも反映する');
  assert.deepEqual(plain(s.dump()[2]), ['佐藤', false, 2, false, '残す']);
  assert.throws(() => f.TASK.updateMasterRows([]), /updateMasterRows できません/);
});
