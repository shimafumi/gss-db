/**
 * テストの準備: モックの上で src/（フレームワーク）とテスト用の定義（fixtures/sampleDb.js）を読み込み、DB の準備をする。
 */
const path = require('node:path');
const { createGasMocks, loadGas, plain, countCalls } = require('../../testing');

const ROOT = path.resolve(__dirname, '../..');
const SAMPLE = path.join(ROOT, 'test', 'fixtures', 'sampleDb.js');

/**
 * @param {{ scriptProperties?: object, others?: object[], prepare?: boolean, order?: (files: string[]) => string[] }} [options]
 *   prepare: false ならDB の準備をしない（シートは無く、t は undefined）。order: src のファイルを読み込む順を変える
 * @returns モックに次を足したもの。gas: loadGas の戻り値、c: GAS のスコープ、t: 起動したときの表（読んだ行を使い回す）、
 *   fresh(): 新しく開いた表、sheet(name): シート、count(fn): fn の中の呼び出しの回数
 */
function boot({ prepare = true, order, ...mockOptions } = {}) {
  const mocks = createGasMocks(mockOptions);
  const gas = loadGas(mocks.globals, { root: ROOT, extraFiles: [SAMPLE], order });
  const c = gas.context;
  if (prepare) c.prepareDb_();
  return {
    ...mocks, gas, c,
    t: prepare ? c.tables_() : undefined,
    fresh: () => c.tables_(),
    sheet: (name) => mocks.active.getSheetByName(name),
    count: (fn) => countCalls(mocks, fn),
  };
}

module.exports = { boot, plain, ROOT };
