/**
 * 写すコマンド（bin/gss-db.js）: npx gss-db sync・check。
 */
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync, spawnSync } = require('node:child_process');
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { changelogRows, compareVersions, upgradeNotes, currentNumber, RENUMBERED } = require('../bin/gss-db');

const BIN = path.resolve(__dirname, '..', 'bin', 'gss-db.js');
const SOURCE = path.resolve(__dirname, '..', 'src', 'gssdb');

/** 使う側のリポジトリに見立てた一時的なフォルダで fn を実行し、終わったら消す */
function inTempRepo(fn) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'gss-db-cli-'));
  try {
    return fn(dir);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

const run = (cwd, ...args) => spawnSync(process.execPath, [BIN, ...args], { cwd, encoding: 'utf8' });

test('sync: src/gssdb/ に写す。前の版にしか無いファイルは消し、ほかのフォルダには触らない', () => {
  inTempRepo((dir) => {
    const dest = path.join(dir, 'src', 'gssdb');
    fs.mkdirSync(dest, { recursive: true });
    fs.writeFileSync(path.join(dest, 'old.js'), '// 前の版');
    fs.writeFileSync(path.join(dir, 'src', 'app.js'), '// 使う側のコード');
    const out = execFileSync(process.execPath, [BIN, 'sync'], { cwd: dir, encoding: 'utf8' });
    assert.match(out, /gss-db \d+\.\d+\.\d+ を src[\\/]gssdb に写しました/);
    assert.match(out, /前の版のファイルを消しました: old\.js/);
    assert.deepEqual(fs.readdirSync(dest).sort(), fs.readdirSync(SOURCE).filter((f) => f.endsWith('.js')).sort());
    assert.equal(fs.readFileSync(path.join(dir, 'src', 'app.js'), 'utf8'), '// 使う側のコード');
  });
});

test('sync: 写したものに LICENSE と同じ文が入る', () => {
  inTempRepo((dir) => {
    run(dir, 'sync');
    const words = (text) => text.replace(/^ \* ?/gm, '').replace(/\s+/g, ' ').trim();
    const license = words(fs.readFileSync(path.resolve(__dirname, '..', 'LICENSE'), 'utf8'));
    assert.ok(words(fs.readFileSync(path.join(dir, 'src', 'gssdb', 'version.js'), 'utf8')).includes(license));
  });
});

test('sync の出力:写しをコミットする形・しない形のどちらでも正しい文（コミットを促さない）。変わらなくても写した版を 1 行出す', () => {
  inTempRepo((dir) => {
    const first = run(dir, 'sync');
    assert.equal(first.status, 0);
    assert.doesNotMatch(first.stdout, /コミット/);
    const again = run(dir, 'sync');
    assert.equal(again.status, 0);
    assert.equal(again.stderr, '');
    assert.match(again.stdout, /^gss-db \d+\.\d+\.\d+ を src[\\/]gssdb に写しました（\d+ ファイル）。\r?\n$/);
  });
});

test('sync: 前に写した版より新しい版を写したら、間の版で要る対応を古い順に出す。写し直しでは出さない', () => {
  inTempRepo((dir) => {
    const dest = path.join(dir, 'src', 'gssdb');
    fs.mkdirSync(dest, { recursive: true });
    fs.writeFileSync(path.join(dest, 'version.js'), 'const GSSDB_VERSION = "0.2.2";\r\n');
    const res = run(dir, 'sync');
    assert.equal(res.status, 0);
    assert.match(res.stdout, /0\.2\.2 から上げました。次の版の対応を確かめてください:\n {2}0\.3\.0（必要）: .*onInsert.*\n {2}0\.4\.0（必要）: .*upgradeDb/);
    assert.doesNotMatch(res.stdout, /0\.2\.1（/, '前に写した版までの対応は出さない');
    assert.match(res.stdout, /詳しくは .*CHANGELOG\.md/);
    assert.doesNotMatch(run(dir, 'sync').stdout, /上げました/);
  });
});

test('upgradeNotes: 対応が「なし」の版は出さない。どれも「なし」ならそう出す。版は数として比べる。初めて写した・下げたときは何も出さない', () => {
  const changelog = [
    '| 版 | 対応 | すること | 変わったこと |',
    '|---|---|---|---|',
    '| 1.10.0 | 場合による | `x` を直す | X |',
    '| 1.9.0 | なし | | Y |',
    '| 1.2.0 | 必要 | z を直す | Z |',
  ].join('\n');
  assert.deepEqual(upgradeNotes(changelog, '1.2.0', '1.10.0'),
    ['1.2.0 から上げました。次の版の対応を確かめてください:', '  1.10.0（場合による）: x を直す']);
  assert.deepEqual(upgradeNotes(changelog, '1.2.0', '1.9.0'), ['1.2.0 から上げました。使う側に要る対応はありません。']);
  assert.deepEqual(upgradeNotes(changelog, null, '1.10.0'), []);
  assert.deepEqual(upgradeNotes(changelog, '1.10.0', '1.9.0'), []);
});

test('CHANGELOG.md: 今の版が先頭にあり、表と節の版がそろう。npm で入れたものにも入る', () => {
  const pkg = require('../package.json');
  const text = fs.readFileSync(path.resolve(__dirname, '..', 'CHANGELOG.md'), 'utf8').replace(/\r\n/g, '\n');
  const rows = changelogRows(text);
  const versions = rows.map((r) => r.version);
  assert.equal(versions[0], pkg.version, '版を上げたら、対応が要らない版でも CHANGELOG.md に書く');
  assert.deepEqual(versions, [...versions].sort((a, b) => compareVersions(b, a)), '新しい版が上');
  assert.deepEqual([...text.matchAll(/^## (\d+\.\d+\.\d+)/gm)].map((m) => m[1]), versions, '表の版ごとに節がある');
  for (const { version, need, action } of rows) {
    assert.ok(['必要', '場合による', 'なし'].includes(need), `${version}: 対応「${need}」`);
    assert.equal(action === '', need === 'なし', `${version}: 対応が要る版にだけ「すること」を書く`);
    if (version.endsWith('.0')) assert.notEqual(need, 'なし', `${version}: 真ん中の数字を上げた版には対応がある`);
  }
  assert.ok(pkg.files.includes('CHANGELOG.md'));
});

test('前の番号: CHANGELOG.md の「前の版の番号」の表と sync の読み替えがそろい、読み替えた版は CHANGELOG にある（最初の版を除く）', () => {
  const text = fs.readFileSync(path.resolve(__dirname, '..', 'CHANGELOG.md'), 'utf8').replace(/\r\n/g, '\n');
  const table = Object.fromEntries([...text.matchAll(/^\| `(\d+\.\d+\.\d+)`(?:（[^）]*）)? \| (\d+\.\d+\.\d+) \|$/gm)].map((m) => [m[1], m[2]]));
  assert.deepEqual(table, RENUMBERED);
  const versions = changelogRows(text).map((r) => r.version);
  for (const [old, now] of Object.entries(RENUMBERED)) {
    if (now !== '0.0.1') assert.ok(versions.includes(now), `${old} → ${now}`);
  }
});

test('sync: 前の番号で写してあれば、今の番号に読み替えて要る対応を出す', () => {
  assert.equal(currentNumber('2.1.0'), '0.2.2');
  assert.equal(currentNumber('0.4.2'), '0.4.2');
  assert.equal(currentNumber(null), null);
  inTempRepo((dir) => {
    const dest = path.join(dir, 'src', 'gssdb');
    fs.mkdirSync(dest, { recursive: true });
    fs.writeFileSync(path.join(dest, 'version.js'), 'const GSSDB_VERSION = "3.0.0";\r\n');
    const res = run(dir, 'sync');
    assert.equal(res.status, 0);
    assert.match(res.stdout, /0\.3\.0 から上げました。次の版の対応を確かめてください:\n {2}0\.4\.0（必要）: .*upgradeDb/);
    assert.doesNotMatch(res.stdout, /0\.3\.0（/);
  });
});

test('check: 写したものが入れた版と同じなら 0。手で直した・足りない・余分なファイルがあれば 1 で、写し直しを案内する', () => {
  inTempRepo((dir) => {
    assert.equal(run(dir, 'check').status, 1, 'まだ写していない');
    run(dir, 'sync');
    assert.equal(run(dir, 'check').status, 0);
    const dest = path.join(dir, 'src', 'gssdb');
    // 改行の違い（git の autocrlf）は同じとみなす
    const tableFile = path.join(dest, 'table.js');
    fs.writeFileSync(tableFile, fs.readFileSync(tableFile, 'utf8').replace(/\n/g, '\r\n'));
    assert.equal(run(dir, 'check').status, 0);
    fs.appendFileSync(tableFile, '\n// 手で直した');
    fs.rmSync(path.join(dest, 'id.js'));
    fs.writeFileSync(path.join(dest, 'extra.js'), '');
    const res = run(dir, 'check');
    assert.equal(res.status, 1);
    assert.match(res.stderr, /足りないファイル: id\.js/);
    assert.match(res.stderr, /余分なファイル: extra\.js/);
    assert.match(res.stderr, /中身が違うファイル: table\.js/);
    assert.match(res.stderr, /npx gss-db sync で写し直してください/);
  });
});

test('--dest で写す先を変えられる。フレームワーク自身には写さない。知らないコマンドは使い方を出す', () => {
  inTempRepo((dir) => {
    assert.equal(run(dir, 'sync', '--dest', 'lib/db').status, 0);
    assert.ok(fs.existsSync(path.join(dir, 'lib', 'db', 'table.js')));
    assert.equal(run(dir, 'check', '--dest', 'lib/db').status, 0);
  });
  assert.equal(run(path.resolve(__dirname, '..'), 'sync').status, 2);
  const res = run(os.tmpdir(), 'copy');
  assert.equal(res.status, 2);
  assert.match(res.stderr, /使い方: npx gss-db sync\|check/);
});
