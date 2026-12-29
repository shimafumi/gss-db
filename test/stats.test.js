/**
 * 計測（stats.js）: gssdbWithStats_ の中の Sheets API の回数・時間・読んだ行の数。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

test('gssdbWithStats_: 読み込み・書き込みの回数と、Sheets API が返した行の数を数える（表でないシートの読み書きも）', () => {
  const { c, t } = boot();
  t.TASK.insertMany([{ id: 'k1', title: 'a' }, { id: 'k2', title: 'b' }]);
  const { result, stats } = c.gssdbWithStats_(() => {
    const f = c.tables_();
    c.gssdbLoad_([f.TASK, f.SUBTASK]);                         // 読み込み 1 回: タスク 3 行（見出しと 2 行）・サブタスク 1 行（見出し）
    f.TASK.update('k1', { title: 'a2' }, { rowHint: 2 });      // 読み込み 1 回（1 行）・書き込み 1 回
    c.gssdbSheetsGet_('TARGET_ID', ["'tasks'!A1:A2"]);        // 読み込み 1 回（2 行）
    c.gssdbSheetsUpdate_('TARGET_ID', [{ range: "'tasks'!Z1", values: [['x']] }]);   // 書き込み 1 回
    return f.TASK.readAll().length;
  });
  assert.equal(result, 2);
  assert.deepEqual(plain({ reads: stats.reads, writes: stats.writes, rowsRead: stats.rowsRead }), { reads: 3, writes: 2, rowsRead: 3 + 1 + 1 + 2 });
  for (const key of ['ms', 'readMs', 'writeMs', 'convertMs']) {
    assert.ok(Number.isFinite(stats[key]) && stats[key] >= 0, `${key}: ${stats[key]}`);
  }
});

test('gssdbWithStats_: 外では数えない。入れ子の内側の値は外側にも足す。失敗しても元に戻す', () => {
  const { c, gas } = boot();
  c.tables_().TASK.readAll();
  assert.equal(gas.get('gssdb_stats_.current'), null);
  const outer = c.gssdbWithStats_(() => {
    c.tables_().TASK.readAll();
    const inner = c.gssdbWithStats_(() => c.tables_().SUBTASK.readAll());
    assert.equal(inner.stats.reads, 1);
    assert.throws(() => c.gssdbWithStats_(() => { c.tables_().TASK.readAll(); throw new Error('失敗'); }), /失敗/);
  });
  assert.equal(outer.stats.reads, 3, '外側 1 回・内側 1 回・失敗した内側 1 回');
  assert.equal(gas.get('gssdb_stats_.current'), null);
});

test('gssdbWithStats_: 回数の上限で待った時間は、Sheets API の時間に入れず、waitMs に数える', () => {
  const { c, sleeps } = boot();
  sleeps.length = 0;
  const { result } = c.gssdbWithQuotaWait_(1, () => c.gssdbWithStats_(() => {
    c.tables_().TASK.readAll();
    c.tables_().SUBTASK.readAll();
  }));
  assert.equal(sleeps.length, 1);
  assert.equal(result.stats.reads, 2);
  assert.ok(result.stats.readMs < sleeps[0], `readMs: ${result.stats.readMs}`);
  assert.ok(result.stats.ms >= sleeps[0], '全体の時間には入る');
  assert.equal(result.stats.waitMs, sleeps[0]);
  const outside = c.gssdbWithStats_(() => c.tables_().TASK.readAll()).stats;
  assert.equal(outside.waitMs, 0, 'gssdbWithQuotaWait_ の外では待たない');
});
