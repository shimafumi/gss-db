/**
 * Sheets API の回数の待ち（quota.js）。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

test('Sheets API の待ち: ふだん（gssdbWithQuotaWait_ の外）は待たない', () => {
  const { c, sleeps } = boot();
  sleeps.length = 0;
  for (let i = 0; i < 60; i++) c.tables_().TASK.readAll();
  assert.deepEqual(sleeps, []);
});

test('Sheets API の待ち: limit 回を超える呼び出しの前だけ待つ。読み込みと書き込みは別に数える。失敗しても元に戻す', () => {
  const { c, gas, sleeps } = boot({ prepare: false });
  for (let i = 0; i < 5; i++) c.gssdb_waitForQuota_('read');
  assert.deepEqual(sleeps, [], 'gssdbWithQuotaWait_ の外では待たない');
  const { waits } = c.gssdbWithQuotaWait_(3, () => {
    for (let i = 0; i < 5; i++) c.gssdb_waitForQuota_('read');
    for (let i = 0; i < 3; i++) c.gssdb_waitForQuota_('write');
  });
  // 4 回目の前に待つと 1 分が過ぎるので、5 回目の前は待たない（モックの時計も sleep の分だけ進む）。書き込みは 3 回なので待たない
  assert.equal(sleeps.length, 1, '読み込みの 4 回目の前だけ');
  assert.ok(sleeps[0] > 59000 && sleeps[0] <= 61000, `いちばん古い呼び出しから 1 分（と余裕の 1 秒）まで待つ: ${sleeps[0]}`);
  assert.deepEqual(plain(waits), { count: 1, ms: sleeps[0] });
  assert.throws(() => c.gssdbWithQuotaWait_(3, () => { throw new Error('失敗'); }), /失敗/);
  assert.equal(gas.get('gssdb_quota_.limit'), 0);
});

test('Sheets API の待ち: 表の読み込み・書き込みと、表でないシートの読み書き（gssdbSheetsGet_・gssdbSheetsUpdate_）も数える', () => {
  const { c, sleeps } = boot();
  sleeps.length = 0;
  c.gssdbWithQuotaWait_(1, () => {
    const t = c.tables_();
    t.SUBTASK.readAll();
    t.TASK.readAll();
    t.TASK.insertMany([{ id: 'q1', title: '待ちの確認' }], 'tester');
  });
  assert.equal(sleeps.length, 1, '2 回目の読み込みの前だけ（書き込みは 1 回目。TASK は読んだので見出しを読み直さない）');

  sleeps.length = 0;
  c.gssdbWithQuotaWait_(1, () => {
    c.gssdbSheetsGet_('TARGET_ID', ["'tasks'!A1"]);
    c.gssdbSheetsUpdate_('TARGET_ID', [{ range: "'tasks'!Z1", values: [['x']] }]);
    c.gssdbSheetsUpdate_('TARGET_ID', [{ range: "'tasks'!Z1", values: [['']] }]);
  });
  assert.equal(sleeps.length, 1, '2 回目の書き込みの前だけ');
});
