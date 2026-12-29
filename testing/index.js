/**
 * 使う側のテストの部品（require("gss-db/testing")）。
 */
const { createGasMocks, FakeSheet, FakeSpreadsheet, FakeRange } = require('./gasMocks');
const { loadGas, sourceFilesInPushOrder } = require('./gasLoader');

/** vm の中で作った配列・オブジェクトは、Array などのクラスが別なので deepEqual の前に普通の値にする */
const plain = (v) => JSON.parse(JSON.stringify(v));

/**
 * fn を実行したときの、getRange（SpreadsheetApp）と Sheets API のメソッドごとの回数。
 * 実行のあとの mocks.sheetsApi.calls には、fn の中の呼び出しだけが残る
 * @param {{ active: FakeSpreadsheet, sheetsApi: { calls: object[] } }} mocks createGasMocks の戻り値
 * @param {() => any} fn
 */
function countCalls({ active, sheetsApi }, fn) {
  for (const s of active.sheets) s.getRangeCalls = 0;
  sheetsApi.calls.length = 0;
  const result = fn();
  const api = (method) => sheetsApi.calls.filter((x) => x.method === method).length;
  return {
    result,
    ranges: active.sheets.reduce((sum, s) => sum + (s.getRangeCalls || 0), 0),
    batchGets: api('batchGet'),
    appends: api('append'),
    updates: api('update'),
    batchUpdates: api('valuesBatchUpdate'),
    spreadsheetBatchUpdates: api('batchUpdate'),
  };
}

module.exports = { createGasMocks, FakeSheet, FakeSpreadsheet, FakeRange, loadGas, sourceFilesInPushOrder, plain, countCalls };
