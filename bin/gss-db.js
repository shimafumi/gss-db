#!/usr/bin/env node
/**
 * 使う側のリポジトリの直下で実行する。
 *   npx gss-db sync [--dest src/gssdb]   入れた版の src/gssdb/ を、使う側の src/gssdb/ に写す（前の版のファイルは置き換える）
 *   npx gss-db check [--dest src/gssdb]  写したものが入れた版と同じか確かめる（違えば終了コード 1）
 *
 * 写したファイルは手で直さない。使う側は、次のどちらかの形で使う（docs/adoption.md の 1 章）:
 *   - 写しをコミットする: sync のあとにコミットし、テストの前に check で確かめる。
 *   - 写しをコミットしない: src/gssdb/ を .gitignore に入れ、postinstall・テスト・型のチェック・clasp push の前に sync を走らせる。
 * sync の出力は、どちらの形でも正しい文にする（コミットを促さない）。
 * 前に写した版より新しい版を写したときは、間の版で要る対応を CHANGELOG.md の表から出す。
 */
const fs = require('node:fs');
const path = require('node:path');

const PACKAGE_ROOT = path.resolve(__dirname, '..');
const SOURCE = path.join(PACKAGE_ROOT, 'src', 'gssdb');
const CHANGELOG = path.join(PACKAGE_ROOT, 'CHANGELOG.md');

/** @returns {string[]} dir の .js ファイルの名前（並べたもの） */
function jsFiles(dir) {
  if (!fs.existsSync(dir)) return [];
  return fs.readdirSync(dir, { withFileTypes: true }).filter((e) => e.isFile() && e.name.endsWith('.js')).map((e) => e.name).sort();
}

/** 改行の違い（git の autocrlf）は同じとみなす */
const read = (file) => fs.readFileSync(file, 'utf8').replace(/\r\n/g, '\n');

/**
 * @param {string} dest 写す先（絶対パス）
 * @returns {{ missing: string[], extra: string[], changed: string[] }}
 */
function diff(dest) {
  const source = jsFiles(SOURCE);
  const copied = jsFiles(dest);
  return {
    missing: source.filter((f) => !copied.includes(f)),
    extra: copied.filter((f) => !source.includes(f)),
    changed: source.filter((f) => copied.includes(f) && read(path.join(SOURCE, f)) !== read(path.join(dest, f))),
  };
}

/** @param {string} dest */
function sync(dest) {
  fs.mkdirSync(dest, { recursive: true });
  const { extra } = diff(dest);
  // 前の版にあって今の版に無いファイル（名前を変えた・やめたもの）を残すと、GAS に古い関数が残るので消す
  for (const f of extra) fs.unlinkSync(path.join(dest, f));
  for (const f of jsFiles(SOURCE)) fs.copyFileSync(path.join(SOURCE, f), path.join(dest, f));
  return extra;
}

/**
 * @param {string} dest
 * @returns {string | null} dest に写してある版（写していなければ null）
 */
function copiedVersion(dest) {
  const file = path.join(dest, 'version.js');
  if (!fs.existsSync(file)) return null;
  const m = read(file).match(/GSSDB_VERSION\s*=\s*["'](\d+\.\d+\.\d+)["']/);
  return m && m[1];
}

/**
 * 0.4.2 より前の番号 → 今の番号（ADR 0015）。
 * 前の番号で写したものが使う側に残っていて、そのままでは今の版より新しく見え、要る対応を出せないため。
 * 0.4.2 からは今の番号でしか出していないので、ここにある番号が写してあれば、必ず前の番号として読んでよい。
 */
const RENUMBERED = {
  '0.1.0': '0.0.1', '1.0.0': '0.1.0', '1.1.0': '0.1.1', '1.2.0': '0.1.2', '1.3.0': '0.1.3',
  '2.0.0': '0.2.0', '2.0.1': '0.2.1', '2.1.0': '0.2.2', '3.0.0': '0.3.0', '4.0.0': '0.4.0', '4.1.0': '0.4.1',
};

/**
 * @param {string | null} copied 写してある版
 * @returns {string | null} 今の番号での版
 */
function currentNumber(copied) {
  return copied && (RENUMBERED[copied] || copied);
}

/** @returns {number} a が新しければ正、古ければ負、同じなら 0 */
function compareVersions(a, b) {
  const [x, y] = [a, b].map((v) => v.split('.').map(Number));
  return x[0] - y[0] || x[1] - y[1] || x[2] - y[2];
}

/**
 * @param {string} changelog CHANGELOG.md の中身
 * @returns {{ version: string, need: string, action: string }[]} 先頭の表の行（書いてある順）
 */
function changelogRows(changelog) {
  return changelog.split('\n').filter((line) => /^\| \d+\.\d+\.\d+ \|/.test(line)).map((line) => {
    const [, version, need, action] = line.split('|').map((cell) => cell.trim());
    return { version, need, action };
  });
}

/**
 * @param {string} changelog CHANGELOG.md の中身
 * @param {string | null} from 前に写した版
 * @param {string} to 今写した版
 * @returns {string[]} 版を上げたときに出す行（対応は、行う順 = 古い版から）。上げていなければ空
 */
function upgradeNotes(changelog, from, to) {
  if (!from || compareVersions(to, from) <= 0) return [];
  const rows = changelogRows(changelog)
    .filter((r) => r.need !== 'なし' && compareVersions(r.version, from) > 0 && compareVersions(r.version, to) <= 0)
    .sort((a, b) => compareVersions(a.version, b.version));
  if (!rows.length) return [`${from} から上げました。使う側に要る対応はありません。`];
  return [
    `${from} から上げました。次の版の対応を確かめてください:`,
    ...rows.map((r) => `  ${r.version}（${r.need}）: ${r.action.replaceAll('`', '')}`),
  ];
}

function main(argv) {
  const [command, ...rest] = argv;
  const at = rest.indexOf('--dest');
  const dest = path.resolve(process.cwd(), at >= 0 ? rest[at + 1] : path.join('src', 'gssdb'));
  if (path.relative(SOURCE, dest) === '') {
    console.error('gss-db: 写す先がフレームワーク自身の src/gssdb です。使う側のリポジトリの直下で実行してください。');
    return 2;
  }
  const version = require(path.join(PACKAGE_ROOT, 'package.json')).version;
  if (command === 'sync') {
    const before = currentNumber(copiedVersion(dest));
    const removed = sync(dest);
    console.log(`gss-db ${version} を ${path.relative(process.cwd(), dest) || '.'} に写しました（${jsFiles(SOURCE).length} ファイル）。`);
    if (removed.length) console.log(`前の版のファイルを消しました: ${removed.join(', ')}`);
    const notes = upgradeNotes(read(CHANGELOG), before, version);
    if (notes.length) console.log([...notes, `詳しくは ${path.relative(process.cwd(), CHANGELOG)}`].join('\n'));
    return 0;
  }
  if (command === 'check') {
    const { missing, extra, changed } = diff(dest);
    if (!missing.length && !extra.length && !changed.length) {
      console.log(`gss-db ${version}: ${path.relative(process.cwd(), dest)} は入れた版と同じです。`);
      return 0;
    }
    console.error(`gss-db ${version}: ${path.relative(process.cwd(), dest)} が入れた版と違います。`);
    if (missing.length) console.error(`  足りないファイル: ${missing.join(', ')}`);
    if (extra.length) console.error(`  余分なファイル: ${extra.join(', ')}`);
    if (changed.length) console.error(`  中身が違うファイル: ${changed.join(', ')}`);
    console.error('  npx gss-db sync で写し直してください（src/gssdb/ は手で直さず、直すときは gss-db のリポジトリで直します）。');
    return 1;
  }
  console.error('使い方: npx gss-db sync|check [--dest src/gssdb]');
  return 2;
}

if (require.main === module) {
  process.exitCode = main(process.argv.slice(2));
}

module.exports = { main, diff, sync, changelogRows, compareVersions, upgradeNotes, currentNumber, RENUMBERED };
