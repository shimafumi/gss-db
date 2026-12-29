/**
 * 表でないシートの部品（sheetsApi.js）: ほかのスプレッドシートの決まった形のシートを読み書きする。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');
const { FakeSpreadsheet } = require('../testing');

test('gssdbSheetsGet_・gssdbSheetsUpdate_: ほかのスプレッドシートの範囲を 1 回で読み書きする（RAW。日付は通し番号）', () => {
  const other = new FakeSpreadsheet('SHEET_ID', '外部の表');
  const sheet = other.insertSheet("12月'26");
  sheet.setRows([['date', 'name'], [new Date(2026, 11, 1), '設計']]);
  const { c, sheetsApi } = boot({ prepare: false, others: [other] });
  const range = `${c.gssdbQuoteSheetName_("12月'26")}!A1:B2`;
  assert.equal(range, "'12月''26'!A1:B2", "シート名の ' は 2 つ重ねる");
  const [values] = c.gssdbSheetsGet_('SHEET_ID', [range]);
  assert.deepEqual(plain(values), [['date', 'name'], [46357, '設計']]);
  assert.deepEqual(plain(c.gssdbSerialToDate_(values[1][0])), plain(new Date(2026, 11, 1)));
  c.gssdbSheetsUpdate_('SHEET_ID', [{ range: `${c.gssdbQuoteSheetName_("12月'26")}!B2`, values: [['=1+1']] }]);
  assert.equal(sheet.getRange(2, 2).getValues()[0][0], '=1+1');
  assert.equal(sheetsApi.calls.at(-1).valueInputOption, 'RAW');
});

test('列の文字・通し番号の変換', () => {
  const { c } = boot({ prepare: false });
  assert.deepEqual([1, 26, 27, 52, 703].map(c.gssdbColumnLetter_), ['A', 'Z', 'AA', 'AZ', 'AAA']);
  const at = new Date(2024, 1, 29, 13, 45, 30);
  assert.equal(c.gssdbSerialToDate_(c.gssdbDateToSerial_(at)).getTime(), at.getTime());
  assert.equal(c.gssdbDateToSerial_(new Date(2026, 11, 10)), 46366);
});
