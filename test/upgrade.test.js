/**
 * シートの形の変更（upgrade.js）: DB の準備（gssdbPrepareDb_）が、実行していない変更だけを実行して記録すること。
 * 途中で止まったときのやり直しは prepare.test.js。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

function setup() {
  const app = boot({ prepare: false });
  const { gas, active } = app;
  /** 定義の upgrades に足す（vm の中の配列なので、push で足す） */
  const addUpgrade = (upgrade) => gas.get('SAMPLE_UPGRADES').push(upgrade);
  const history = () => active.getSheetByName('_gssdb_upgrades');
  const recordedIds = () => plain(history().dump().slice(1).map((r) => r[0]));
  return { ...app, addUpgrade, history, recordedIds };
}

/** 架空の変更: タスクのシートの見出し「memo_old」を「memo」にする（無ければ何もしない） */
function renameMemo(calls) {
  return {
    id: '20261210-1000-rename-memo', description: '見出し「memo_old」を「memo」にする',
    run: (ss) => {
      calls.push('rename-memo');
      const sheet = ss.getSheetByName('tasks');
      const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const col = header.indexOf('memo_old');
      if (col < 0) return [];
      sheet.getRange(1, col + 1, 1, 1).setValues([['memo']]);
      return ['tasks: 見出しを変更 memo_old → memo'];
    },
  };
}

test('新しいスプレッドシート: 記録のシート「_gssdb_upgrades」を隠して作り、基準から変更を順に当てる。基準に含む変更は、実行せずに記録する', () => {
  const { c, gas, active, history, recordedIds } = setup();
  const calls = [];
  const sample = gas.get('SAMPLE_DB');
  const TASK = { ...sample.tables.TASK, columns: sample.tables.TASK.columns.map((col) => (col.name === 'memo' ? { ...col, name: 'memo_old' } : col)) };
  const has = sample.tables.TASK.columns.some((col) => col.name === 'memo');
  const tables = { ...sample.tables, TASK: has ? TASK : { ...TASK, columns: [...TASK.columns, { key: 'memo', name: 'memo_old', type: 'text' }] } };
  const def = { ...sample, baseline: { upgradeId: 'old', tables },
    upgrades: () => [{ id: 'old', description: '基準に含む', run: () => { calls.push('old'); } }, renameMemo(calls)] };
  const results = plain(c.gssdbPrepareDb_(def));
  assert.equal(results[0], '_gssdb_upgrades: 作成（「old」までの変更は基準に含む）');
  assert.ok(results.includes('tasks: 作成') && results.includes('  tasks: 見出しを変更 memo_old → memo'), results.join('\n'));
  assert.ok(!results.some((line) => /作成済み/.test(line)), results.join('\n'));
  assert.equal(active.getSheets()[0], history(), 'ほかのシートより先に、作っている途中の印を作る');
  assert.equal(history().isSheetHidden(), true);
  assert.equal(history().frozenRows, 1);
  assert.deepEqual(plain(history().dump()[0]), ['id', 'description', 'applied_at', 'applied_by']);
  assert.deepEqual(recordedIds(), ['old', '20261210-1000-rename-memo']);
  assert.equal(history().dump()[1][3], 'tester', '実行者はメールアドレスの @ より前');
  assert.deepEqual(plain(c.gssdbPrepareDb_(def)).slice(0, 2), ['_gssdb_upgrades: 作成済み', '実行する DB の更新はありません（すべて実行済み）']);
  assert.deepEqual(recordedIds(), ['old', '20261210-1000-rename-memo'], '2 回目は記録を増やさない');
  assert.deepEqual(calls, ['rename-memo']);
  assert.ok(active.getSheetByName('tasks').dump()[0].includes('memo'));
});

test('今あるスプレッドシート: 実行していない変更だけを順に実行して 1 件ずつ記録し、2 回目は実行しない。スクリプトのロックの中で行う', () => {
  const { c, active, addUpgrade, recordedIds, logs, lock } = setup();
  c.prepareDb_();
  const sheet = active.getSheetByName('tasks');
  sheet.setCell(1, sheet.getLastColumn() + 1, 'memo_old');
  const calls = [];
  addUpgrade(renameMemo(calls));   // push のあとに足された変更
  addUpgrade({ id: '20261210-1100-second', description: '2 つめ', run: () => { calls.push(['second', recordedIds()]); } });

  lock.calls.length = 0;
  const results = plain(c.prepareDb_());
  assert.deepEqual(results.slice(0, 5), ['_gssdb_upgrades: 作成済み', 'DB の更新を 2 件実行しました',
    '20261210-1000-rename-memo: 見出し「memo_old」を「memo」にする', '  tasks: 見出しを変更 memo_old → memo', '20261210-1100-second: 2 つめ']);
  assert.deepEqual(plain(calls), ['rename-memo', ['second', ['20261210-1000-rename-memo']]], '1 件ずつ記録してから次に進む');
  assert.equal(sheet.dump()[0].at(-1), 'memo');
  assert.deepEqual(recordedIds(), ['20261210-1000-rename-memo', '20261210-1100-second']);
  assert.ok(logs.some((x) => String(x).includes('DB の更新を 2 件実行しました')), '実行ログにも出す');
  assert.deepEqual(plain(lock.calls), ['tryLock', 'release'], '始めから終わりまで 1 つのロックの中');

  assert.ok(plain(c.prepareDb_()).includes('実行する DB の更新はありません（すべて実行済み）'));
  assert.equal(calls.length, 2, '2 回目は実行しない');
});

test('変更が失敗したら、それより前の変更だけを記録して止まり、列も足さない（直してからやり直すと、失敗した変更から実行する）', () => {
  const { c, gas, active, addUpgrade, recordedIds, cache } = setup();
  c.prepareDb_();
  const sample = gas.get('SAMPLE_DB');
  const TASK = { ...sample.tables.TASK, columns: [...sample.tables.TASK.columns, { key: 'place', name: 'place', type: 'text' }] };
  const def = { ...sample, tables: { ...sample.tables, TASK } };
  let fail = true;
  const calls = [];
  addUpgrade({ id: 'a', description: 'A', run: () => { calls.push('a'); } });
  addUpgrade({ id: 'b', description: 'B', run: () => { calls.push('b'); if (fail) throw new Error('失敗'); } });
  addUpgrade({ id: 'c', description: 'C', run: () => { calls.push('c'); } });
  c.tables_().PERSON.readAll();
  assert.equal(cache.store.size, 1);
  assert.throws(() => c.gssdbPrepareDb_(def), /失敗/);
  assert.deepEqual(recordedIds(), ['a']);
  assert.ok(!active.getSheetByName('tasks').dump()[0].includes('place'), '失敗したら、列を足さない');
  assert.equal(cache.store.size, 0, '前の変更がシートを変えているかもしれないので、失敗してもキャッシュを消す');
  fail = false;
  c.gssdbPrepareDb_(def);
  assert.deepEqual(calls, ['a', 'b', 'b', 'c']);
  assert.deepEqual(recordedIds(), ['a', 'b', 'c']);
  assert.ok(active.getSheetByName('tasks').dump()[0].includes('place'));
});

test('記録のシートが無い今のスプレッドシート: 記録のシートを作り、すべての変更を実行する（実行済みとは見なさない）', () => {
  const { c, active, addUpgrade, recordedIds } = setup();
  c.prepareDb_();
  active.deleteSheet(active.getSheetByName('_gssdb_upgrades'));
  const calls = [];
  addUpgrade(renameMemo(calls));
  assert.deepEqual(plain(c.prepareDb_()).slice(0, 2), ['_gssdb_upgrades: 作成', 'DB の更新を 1 件実行しました']);
  assert.deepEqual(calls, ['rename-memo']);
  assert.deepEqual(recordedIds(), ['20261210-1000-rename-memo']);
});

test('記録のシートの名前・実行者は、定義の upgradeSheetName・currentUser で変えられる。スプレッドシートを渡せる', () => {
  const { c, gas, others } = setup();
  const def = { ...gas.get('SAMPLE_DB'), upgradeSheetName: '_migrations', currentUser: () => 'admin', baseline: { tables: gas.get('SAMPLE_DB').tables },
    upgrades: () => [{ id: 'u1', description: 'U1', run: () => {} }] };
  const { FakeSpreadsheet } = require('../testing');
  const other = new FakeSpreadsheet('OTHER_ID', 'ほか');
  others.push(other);
  c.gssdbPrepareDb_(def, { spreadsheet: other });
  const history = other.getSheetByName('_migrations');
  assert.deepEqual(plain(history.dump().slice(1).map((r) => [r[0], r[3]])), [['u1', 'admin']]);
  assert.ok(other.getSheetByName('tasks'));
  c.gssdbRebuildIndexes_(def, { spreadsheet: other });
  assert.equal(c.SpreadsheetApp.getActiveSpreadsheet().getSheets().length, 0, '既定のスプレッドシートには作らない');
});
