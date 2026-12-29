/**
 * DB の準備（gssdbPrepareDb_）と索引の作り直し（gssdbRebuildIndexes_）（setup.js）: 1 回で最後まで終わること・どこで止まってもやり直せること・
 * 2 回目は何も変わらないこと・足りないものがあれば何もせずに案内すること。
 * 変更処理の実行と記録は upgrade.test.js、シート・列の用意は table.test.js。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');
const { FakeSheet, FakeSpreadsheet, FakeRange } = require('../testing');

const at = (y, m, d) => new Date(y, m - 1, d, 9);
const log = (name, start) => ({ recorder: 'tester', name, start, createdAt: at(2026, 1, 1) });
const DEFAULTS = {
  WORK_LOG: [log('a', at(2025, 5, 1)), log('b', at(2026, 5, 1)), log('c', at(2026, 6, 1))],
  TEMPLATE: [{ template: 't', order: 1, name: 'x' }, { template: 't', order: 2, name: 'y' }],
};

/**
 * 区画・索引・連番のどれもある小さな定義（最初の表が区画の表）。基準は u1 まで。u2 は、基準の初期値の「y」を「z」に変える。
 * 変更処理は、実行した id を calls に残す
 */
function pboot({ defOf = (def) => def } = {}) {
  const app = boot({ prepare: false });
  const { SUBTASK, TEMPLATE } = app.gas.get('SAMPLE_INDEXED_DB').tables;
  const { WORK_LOG } = app.gas.get('SAMPLE_PARTITIONED_INDEXED_DB').tables;
  const calls = [];
  const tables = { WORK_LOG: { ...WORK_LOG, system: { id: { generate: 'sequential' } } }, SUBTASK, TEMPLATE };
  const def = defOf({
    ...app.gas.get('SAMPLE_DB'),
    tables,
    baseline: { upgradeId: 'u1', tables: { ...tables, TEMPLATE: { ...TEMPLATE, sheetName: 'old_templates' } }, defaults: DEFAULTS },
    upgrades: () => [
      { id: 'u1', description: 'u1', run: () => { calls.push('u1'); } },
      { id: 'u2', description: 'u2', run: (ss, ctx) => {
        calls.push('u2');
        // 途中で止まってやり直しても同じ結果になるように書く（使う側の変更処理と同じ）
        const [sheet] = ctx.sheetsOf(ss.getSheetByName('old_templates') ? 'old_templates' : 'templates');
        const row = sheet.dump().findIndex((r) => r[2] === 'y');
        if (row > 0) sheet.getRange(row + 1, 3, 1, 1).setValues([['z']]);
        return ctx.renameTable('old_templates', 'templates');
      } },
    ],
  });
  const prepare = (d = def) => plain(app.c.gssdbPrepareDb_(d));
  return { ...app, def, calls, prepare, open: (d = def) => app.c.gssdbOpen_(d) };
}

/** すべてのシートの中身（日時の列は除く） */
const dumpAll = (ss) => plain(ss.getSheets().map((s) => {
  const [header = [], ...rows] = s.dump();
  const keep = header.map((h) => !['created_at', 'updated_at', 'applied_at'].includes(h));
  return { name: s.getName(), hidden: s.isSheetHidden(), frozen: s.getFrozenRows(), rows: [header, ...rows].map((r) => r.filter((_, i) => keep[i])) };
})).sort((a, b) => (a.name < b.name ? -1 : 1));

/**
 * fn の中で、シートへの書き込み（SpreadsheetApp・Sheets API）の n 回目を失敗させる
 * @returns {{ failed: boolean, count: number }} failed: 失敗させたか。count: 書き込もうとした回数
 */
function interruptAt(app, n, fn) {
  const api = app.globals.Sheets.Spreadsheets;
  const points = [[FakeSpreadsheet.prototype, 'insertSheet'], [FakeRange.prototype, 'setValues'], [FakeRange.prototype, 'setNumberFormat'],
    ...['setName', 'hideSheet', 'setFrozenRows', 'clear'].map((name) => [FakeSheet.prototype, name]),
    [api, 'batchUpdate'], [api.Values, 'append']];
  let count = 0;
  const saved = points.map(([target, name]) => {
    const original = target[name];
    target[name] = function (...args) {
      if (++count === n) throw new Error('途中で止まった');
      return original.apply(this, args);
    };
    return () => { target[name] = original; };
  });
  try {
    fn();
    return { failed: false, count };
  } catch (e) {
    if (!/途中で止まった/.test(e.message)) throw e;
    return { failed: true, count };
  } finally {
    saved.forEach((restore) => restore());
  }
}

test('新しいスプレッドシート: どの書き込みで止まっても、もう一度実行すれば最後まで終わる。基準に含む変更処理は実行しない', () => {
  const expected = pboot();
  const total = interruptAt(expected, 0, () => expected.prepare()).count;
  assert.ok(total > 30, `書き込みが ${total} 回`);
  const read = (app) => plain(['WORK_LOG', 'SUBTASK', 'TEMPLATE'].map((k) => app.open()[k].readAll().map((r) => r.name)));
  assert.deepEqual(read(expected), [['a', 'b', 'c'], [], ['x', 'z']]);
  assert.deepEqual(plain(expected.open().WORK_LOG.readAll().map((r) => r.id)), [1, 2, 3]);
  for (let n = 1; n <= total; n++) {
    const app = pboot();
    assert.equal(interruptAt(app, n, () => app.prepare()).failed, true, `${n} 回目`);
    app.prepare();
    assert.deepEqual(read(app), read(expected), `${n} 回目で止まったあと`);
    assert.ok(app.calls.length && app.calls.every((id) => id === 'u2'), `${n} 回目で止まったあと: 実行した変更処理 ${app.calls}`);
    assert.deepEqual(plain(app.c.gssdbPendingUpgrades_(app.def)), []);
    assert.deepEqual(dumpAll(app.active), dumpAll(expected.active), `${n} 回目で止まったあと`);
  }
});

test('今あるスプレッドシート: 1 回の実行で、変更処理・列の追加・索引の作り直しまで終わる。続けて実行しても、何も変わらない', () => {
  const app = pboot();
  app.prepare();
  const columns = [...app.def.tables.WORK_LOG.columns.map((col) => (col.key === 'recorder' ? { ...col, name: 'person' } : col)),
    { key: 'place', name: 'place', type: 'text' }];
  const def = { ...app.def, tables: { ...app.def.tables, WORK_LOG: { ...app.def.tables.WORK_LOG, columns } },
    upgrades: () => [...app.def.upgrades(), { id: 'u3', description: '見出しを変える', run: (ss, ctx) => {
      app.calls.push('u3');
      ctx.sheetsOf('WORK_LOG').forEach((s) => s.setCell(1, s.dump()[0].indexOf('recorder') + 1, 'person'));
    } }] };
  const results = app.prepare(def);
  assert.deepEqual(app.calls, ['u2', 'u3']);
  for (const y of ['2025', '2026']) {
    assert.ok(results.includes(`work_logs_${y}: 作成済み（列を追加: place）`), results.join('\n'));
    assert.ok(!app.sheet(`work_logs_${y}`).dump()[0].includes('recorder'));
  }
  const reads = app.count(() => app.open(def).WORK_LOG.readBy('recorder', 'tester'));
  assert.deepEqual([reads.result.length, app.sheet('_gssdb_index').dump().filter((r) => r[1] === 'person').length], [3, 2], '新しい見出しの索引');
  const before = dumpAll(app.active);
  assert.ok(!app.prepare(def).some((line) => /初期値|列を追加|実行しました|: 作成$/.test(line)));
  assert.deepEqual(dumpAll(app.active), before);
  assert.deepEqual(app.calls, ['u2', 'u3']);
});

test('定義の間違いは、シートを変える前に Error にする', () => {
  const app = pboot({ defOf: (def) => ({ ...def, tables: { ...def.tables, SUBTASK: { ...def.tables.SUBTASK, cached: true } } }) });
  assert.throws(() => app.prepare(), /キャッシュできません/);
  assert.equal(app.active.getSheets().length, 0);
  for (const [message, defOf] of [
    [/baseline\.tables がありません/, (def) => ({ ...def, baseline: { upgradeId: 'u1' } })],
    [/baseline\.defaults の表「TASK」が、基準の表にありません/, (def) => ({ ...def, baseline: { ...def.baseline, defaults: { TASK: [] } } })],
    [/キャッシュできません/, (def) => ({ ...def, baseline: { ...def.baseline, tables: { SUBTASK: { ...def.tables.SUBTASK, cached: true } }, defaults: {} } })],
  ]) {
    const wrong = pboot({ defOf });
    assert.throws(() => wrong.prepare(), message);
    assert.equal(wrong.active.getSheets().length, 0, String(message));
  }
  const old = pboot();
  assert.throws(() => old.c.gssdbPrepareDb_(old.def, { defaults: {} }), /baseline\.defaults に書いてください/);
});

test('基準にまとめる: まとめた形で作っても、順に当てたのと同じ。実行していない変更が upgrades に無いスプレッドシートは、何もせずに止まる', () => {
  const before = pboot();
  before.prepare();
  const squash = (def) => ({ ...def, baseline: { upgradeId: 'u2', tables: def.tables,
    defaults: { ...DEFAULTS, TEMPLATE: [DEFAULTS.TEMPLATE[0], { ...DEFAULTS.TEMPLATE[1], name: 'z' }] } } });
  const kept = pboot({ defOf: squash });   // まとめた処理を upgrades に残したまま
  kept.prepare();
  assert.deepEqual(kept.calls, []);
  assert.deepEqual(dumpAll(kept.active), dumpAll(before.active));

  const removed = (def) => ({ ...squash(def), upgrades: () => [] });
  const fresh = pboot({ defOf: removed });
  fresh.prepare();
  assert.deepEqual(plain(fresh.sheet('_gssdb_upgrades').dump().slice(1).map((r) => r[0])), ['u2']);
  fresh.prepare();
  const state = dumpAll(before.active);
  before.prepare(removed(before.def));   // 実行し終えたスプレッドシートは、そのまま使える
  assert.deepEqual(dumpAll(before.active), state);

  const late = pboot({ defOf: (def) => ({ ...def, baseline: { ...def.baseline, upgradeId: undefined }, upgrades: () => def.upgrades().slice(0, 1) }) });
  late.prepare();   // u1 までの版
  const lateState = dumpAll(late.active);
  for (const name of ['gssdbPrepareDb_', 'gssdbRebuildIndexes_']) {
    assert.throws(() => late.c[name](removed(late.def)), (e) => e.name === 'GssdbError' && /基準に含めた DB の更新「u2」をまだ実行していません/.test(e.message));
  }
  assert.deepEqual(dumpAll(late.active), lateState);
});

test('ctx.createTable: 今あるスプレッドシートにも新しいスプレッドシートにも、初期値のある表を足す。ほかの表の索引は変えない', () => {
  const add = (def) => {
    const PLACE = { sheetName: 'places', versioned: true, system: { id: { generate: 'sequential' } }, indexes: [{ column: 'name' }],
      columns: [{ key: 'name', name: 'name', type: 'text' }] };
    return { ...def, tables: { ...def.tables, PLACE }, upgrades: () => [...def.upgrades(),
      { id: 'u3', description: '場所を足す', run: (ss, ctx) => ctx.createTable(PLACE, [{ name: '東' }, { name: '西' }]) }] };
  };
  const existing = pboot();
  existing.prepare();
  const def = add(existing.def);
  assert.ok(existing.prepare(def).includes('  places: 初期値を 2 行書きました'));
  const fresh = pboot({ defOf: add });
  fresh.prepare();
  assert.deepEqual(plain(fresh.open().PLACE.readBy('name', '西').map((r) => [r.id, r.name])), [[2, '西']]);
  const rows = (app) => dumpAll(app.active).filter((s) => s.name !== '_gssdb_catalog');
  assert.deepEqual(rows(existing), rows(fresh));
  fresh.open().PLACE.readAll().forEach((r) => fresh.open().PLACE.deleteById(r.id));
  fresh.prepare();
  assert.deepEqual(plain(fresh.open().PLACE.readAll()), [], '消した初期値は、また書かない');
});

test('区画がまだ無い区画の表の名前を、基準のあとで何度変えても、新しいスプレッドシートで順に当てられる', () => {
  const app = pboot({ defOf: (def) => {
    const named = (sheetName) => ({ ...def.tables.WORK_LOG, sheetName });
    const rename = (from, to) => ({ id: to, description: to, run: (ss, ctx) => {
      ctx.sheetsOf(from);
      return ctx.renameTable(from, to);
    } });
    return { ...def, tables: { WORK_LOG: named('d') }, baseline: { tables: { WORK_LOG: named('a') } },
      upgrades: () => [rename('a', 'b'), rename('b', 'c'), rename('c', 'd')] };
  } });
  app.prepare();
  assert.deepEqual(plain(app.sheet('_gssdb_sequences').dump().slice(1).map((r) => r[0])), ['d']);
  app.open().WORK_LOG.insertMany([log('x', at(2026, 1, 1))]);
  assert.equal(app.sheet('d_2026').getName(), 'd_2026');
  const typo = { ...app.def, upgrades: () => [...app.def.upgrades(), { id: 'typo', description: '', run: (ss, ctx) => { ctx.sheetsOf('e'); } }] };
  assert.throws(() => app.prepare(typo), /シート「e」がありません/);
});

test('索引の作り直し: 人が行を消した・セルを直した・番号を小さくしたあとを直す。データの表・記録のシートは変えない', (t) => {
  t.mock.method(console, 'warn', () => {});
  const app = pboot();
  app.prepare();
  app.prepare();
  const sheet = app.sheet('work_logs_2026');
  sheet.deleteRow(2);   // 「b」
  sheet.setCell(2, sheet.dump()[0].indexOf('recorder') + 1, '直した人');
  app.sheet('_gssdb_sequences').setCell(2, 2, 0);
  const others = () => dumpAll(app.active).filter((s) => !['_gssdb_index', '_gssdb_sequences'].includes(s.name));
  const before = others();
  const results = plain(app.c.gssdbRebuildIndexes_(app.def));
  assert.deepEqual(results, ['_gssdb_sequences: work_logs の最後の番号 3', '_gssdb_index: 作成済み', '_gssdb_index: work_logs_2025 の索引を作り直しました（1 行）',
    '_gssdb_index: work_logs_2026 の索引を作り直しました（1 行）', '_gssdb_index: subtasks の索引を作り直しました（0 行）']);
  assert.deepEqual(others(), before);
  console.warn.mock.resetCalls();
  assert.deepEqual(plain(app.open().WORK_LOG.readBy('recorder', '直した人').map((r) => r.name)), ['c']);
  assert.equal(console.warn.mock.callCount(), 0);
  assert.deepEqual(plain(app.open().WORK_LOG.insertMany([log('d', at(2026, 7, 1))]).map((r) => r.id)), [4]);
  assert.deepEqual(plain(app.c.gssdbRebuildIndexes_({ ...app.def, tables: { TEMPLATE: app.def.tables.TEMPLATE } })), ['索引のある表・連番の表はありません']);
});

test('索引の作り直し: 実行していない変更処理がある・シートや列が足りないときは、何もせずに DB の準備を案内する', () => {
  const pending = (def) => ({ ...def, upgrades: () => [{ id: 'u9', description: '', run: () => { throw new Error('実行しない'); } }] });
  const cases = [
    [/DB の準備がまだ終わっていません/, (app) => app.active.getSheets().forEach((s) => app.active.deleteSheet(s))],
    [/DB の更新が済んでいません（u9）/, () => {}, pending],
    [/目録のシート「_gssdb_catalog」がありません/, (app) => app.active.deleteSheet(app.sheet('_gssdb_catalog'))],
    [/索引のシート「_gssdb_index」がありません/, (app) => app.active.deleteSheet(app.sheet('_gssdb_index'))],
    [/採番の記録のシート「_gssdb_sequences」がありません/, (app) => app.active.deleteSheet(app.sheet('_gssdb_sequences'))],
    [/シート「work_logs_2025」がありません/, (app) => app.active.deleteSheet(app.sheet('work_logs_2025'))],
    [/シート「subtasks」に列がありません: task_id/, (app) => app.sheet('subtasks').setCell(1, 2, 'x')],
  ];
  for (const [message, breakIt, defOf = (def) => def] of cases) {
    const app = pboot();
    app.prepare();
    breakIt(app);
    const before = dumpAll(app.active);
    assert.throws(() => app.c.gssdbRebuildIndexes_(defOf(app.def)),
      (e) => e.name === 'GssdbError' && message.test(e.message) && /DB の準備（gssdbPrepareDb_）を実行してください。$/.test(e.message), String(message));
    assert.deepEqual(dumpAll(app.active), before, String(message));
  }
});

test('案内の文: 定義の adminFunctions があれば、使う側の関数の名前を出す', (t) => {
  const warn = t.mock.method(console, 'warn', () => {});
  const app = pboot({ defOf: (def) => ({ ...def, adminFunctions: { prepareDb: 'setUpDatabase', rebuildIndexes: 'repairDatabase' } }) });
  app.prepare();
  app.prepare();
  app.sheet('work_logs_2026').deleteRow(2);
  app.open().WORK_LOG.readBy('recorder', 'tester');
  assert.match(warn.mock.calls[0].arguments[0], /索引を使わずに読みます。索引の作り直し（repairDatabase）を実行してください。$/);
  app.sheet('_gssdb_sequences').setCell(2, 2, 'こわれた値');
  assert.throws(() => app.open().WORK_LOG.reserveIds(1), /正しい番号がありません。索引の作り直し（repairDatabase）を実行してください。$/);
  app.sheet('_gssdb_sequences').deleteRow(2);
  assert.throws(() => app.open().WORK_LOG.reserveIds(1), /正しい番号がありません。DB の準備（setUpDatabase）を実行してください。$/);
  app.active.deleteSheet(app.sheet('subtasks'));
  assert.throws(() => app.open().SUBTASK.readAll(), /シート「subtasks」がありません。DB の準備（setUpDatabase）を実行してください。$/);
});
