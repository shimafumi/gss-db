/**
 * src/ の GAS のソースを、GAS と同じく「1 つのグローバルスコープ」に読み込む。
 * 読み込み順は、.clasp.json.example（pushOrderFile）の filePushOrder を先に、残りをパスのアルファベット順にする
 * （clasp が push する順と同じ。.clasp.<環境>.json は環境ごとで git の管理外なので、どの環境でも同じ設定の example を見る）。
 */
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

/**
 * @param {string} root
 * @param {string} srcDir
 * @param {string} pushOrderFile
 * @returns {string[]} srcDir からの相対パス
 */
function readFilePushOrder(root, srcDir, pushOrderFile) {
  const file = path.join(root, pushOrderFile);
  if (!fs.existsSync(file)) return [];
  const order = JSON.parse(fs.readFileSync(file, 'utf8')).filePushOrder || [];
  return order.map((p) => path.relative(path.join(root, srcDir), path.resolve(root, p)).split(path.sep).join('/'));
}

function listSourceFiles(dir, base = '') {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const rel = base ? `${base}/${entry.name}` : entry.name;
    if (entry.isDirectory()) return listSourceFiles(path.join(dir, entry.name), rel);
    return /\.(js|gs)$/.test(entry.name) ? [rel] : [];
  });
}

/**
 * @param {{ root?: string, srcDir?: string, pushOrderFile?: string }} [options]
 * @returns {string[]} srcDir からの相対パス（読み込む順）
 */
function sourceFilesInPushOrder({ root = process.cwd(), srcDir = 'src', pushOrderFile = '.clasp.json.example' } = {}) {
  const all = listSourceFiles(path.join(root, srcDir)).sort();
  const first = readFilePushOrder(root, srcDir, pushOrderFile).filter((f) => all.includes(f));
  return [...first, ...all.filter((f) => !first.includes(f))];
}

/**
 * @param {object} globals GAS のグローバルのサービス（モック。createGasMocks().globals に、使う側のモックを足したもの）
 * @param {{ root?: string, srcDir?: string, pushOrderFile?: string, extraFiles?: string[], order?: (files: string[]) => string[] }} [options]
 *   root: リポジトリの直下（既定は今のフォルダ）。srcDir: push するフォルダ（root から）。
 *   extraFiles: src のあとに読み込むファイル（絶対パス。テスト用の定義など）。order: 読み込む順を変える（順に頼っていないかの確認用）
 * @returns {{ context: object, get: (expr: string) => any, files: string[] }}
 */
function loadGas(globals, { root = process.cwd(), srcDir = 'src', pushOrderFile = '.clasp.json.example', extraFiles = [], order } = {}) {
  const context = vm.createContext({ ...globals });
  const inOrder = sourceFilesInPushOrder({ root, srcDir, pushOrderFile });
  const files = order ? order(inOrder) : inOrder;
  for (const rel of files) {
    vm.runInContext(fs.readFileSync(path.join(root, srcDir, rel), 'utf8'), context, { filename: `${srcDir}/${rel}` });
  }
  for (const file of extraFiles) {
    vm.runInContext(fs.readFileSync(file, 'utf8'), context, { filename: file });
  }
  return { context, files, get: (expr) => vm.runInContext(expr, context) };
}

module.exports = { loadGas, sourceFilesInPushOrder };
