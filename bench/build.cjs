/**
 * npm run bench:build: 計測の関数を、単独の GAS プロジェクトに push する形で bench/build/ に集める。
 * src/gssdb/ を bench/build/gssdb/ に、bench/ の benchShapes.js・benchScan.js・benchLookup.js・benchVacuum.js・verifyShapes.js・appsscript.json を bench/build/ に写す。
 * bench/build/ のほかのファイル（clasp の .clasp.json・利用者が足したファイル）は残す。
 */
const fs = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '..');
const out = path.join(__dirname, 'build');

fs.mkdirSync(out, { recursive: true });
// 前の版で消えたファイルが残らないよう、gssdb/ だけは作り直す
fs.rmSync(path.join(out, 'gssdb'), { recursive: true, force: true });
fs.cpSync(path.join(root, 'src', 'gssdb'), path.join(out, 'gssdb'), { recursive: true });
const files = ['benchShapes.js', 'benchScan.js', 'benchLookup.js', 'benchVacuum.js', 'verifyShapes.js', 'appsscript.json'];
for (const file of files) {
  fs.copyFileSync(path.join(__dirname, file), path.join(out, file));
}
console.log(`bench/build/ に集めました（gssdb/・${files.join('・')}）。bench/build/ で clasp push してください。`);
