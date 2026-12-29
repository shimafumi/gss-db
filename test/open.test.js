/**
 * 表を開く（open.js）・定義の確かめ・既定のスプレッドシート・名前の決まり・読み込み順。
 */
const fs = require('node:fs');
const path = require('node:path');
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain, ROOT } = require('./helpers/boot');
const { FakeSpreadsheet } = require('../testing');

test('gssdbOpen_: 定義の表ごとの GssdbTable を作る（キーは定義と同じ）。呼ぶたびに新しく作る', () => {
  const { c, gas } = boot();
  const t = c.tables_();
  assert.deepEqual(Object.keys(t), Object.keys(gas.get('SAMPLE_DB.tables')));
  assert.ok(t.TASK instanceof gas.get('GssdbTable'));
  assert.equal(t.TASK.def.sheetName, 'tasks');
  assert.notEqual(c.tables_().TASK, t.TASK);
});

test('定義の確かめ: 知らない列の型・like が組み込みでない型・versioned の表に要る列が無いときは、開くときに Error', () => {
  const { c } = boot({ prepare: false });
  const table = (columns, versioned = false) => ({ tables: { X: { sheetName: 'X', versioned, columns } } });
  assert.throws(() => c.gssdbOpen_(table([{ key: 'a', name: 'A', type: 'money' }])), /表「X」の列「A」の型「money」がありません/);
  assert.throws(() => c.gssdbOpen_({ ...table([{ key: 'a', name: 'A', type: 'money' }]), columnTypes: { money: { like: 'rank' } } }),
    /like「rank」は組み込みの型ではありません/);
  assert.ok(c.gssdbOpen_(table([], true)).X, 'システムの列は書かなくてよい');
  assert.throws(() => c.gssdbOpen_({ tables: { X: { sheetName: 'X', versioned: false, columns: [], onUpdate: () => ({}) } } }),
    /表「X」: onUpdate は versioned の表だけに書けます/);
});

test('システムの列: ID・使う側の列・版・削除の列の順に持つ。versioned でない表は削除の列だけ。見出しは system で変えられる', () => {
  const { c } = boot({ prepare: false });
  const open = (def) => c.gssdbOpen_({ tables: { X: { sheetName: 'X', versioned: true, columns: [{ key: 'a', name: 'A', type: 'text' }], ...def } } }).X;
  const columns = (t) => plain(t.columns_.map((col) => [col.key, col.name, col.base]));
  assert.deepEqual(columns(open({})), [['id', 'id', 'id'], ['a', 'A', 'text'], ['version', 'version', 'number'], ['deleted', 'deleted', 'boolean']]);
  assert.deepEqual(columns(open({ versioned: false })), [['a', 'A', 'text'], ['deleted', 'deleted', 'boolean']]);
  assert.deepEqual(columns(open({ system: { id: { name: '番号', generate: 'sequential' }, deleted: { name: '消した' } } })),
    [['id', '番号', 'number'], ['a', 'A', 'text'], ['version', 'version', 'number'], ['deleted', '消した', 'boolean']]);
  assert.equal(open({ system: { id: { generate: 'uuid' } } }).idColumn_.base, 'id');
  assert.equal(open({ system: { id: { generate: 'none' } } }).idColumn_.base, 'id');
  assert.equal(open({ system: { id: { generate: 'none', type: 'number' } } }).idColumn_.base, 'number');
  assert.ok(open({ versioned: false, columns: [{ key: 'id', name: 'id', type: 'text' }] }), 'versioned でない表の id は、使う側の列');
});

test('システムの列の確かめ: columns に書く・知らない項目・書けない組み合わせ・見出しの重なりは、開くときに Error', () => {
  const { c } = boot({ prepare: false });
  const open = (def) => () => c.gssdbOpen_({ tables: { X: { sheetName: 'X', versioned: true, columns: [], ...def } } });
  assert.throws(open({ columns: [{ key: 'id', name: '番号', type: 'id' }, { key: 'version', name: 'version', type: 'number' }] }),
    /表「X」: columns に id・version は書けません.*system: \{ id: \{ name: "番号" \}, version: \{ name: "version" \} \}/);
  assert.throws(open({ versioned: false, columns: [{ key: 'deleted', name: 'deleted', type: 'boolean' }] }), /columns に deleted は書けません/);
  assert.throws(open({ system: { ID: {} } }), /system に ID は書けません/);
  assert.throws(open({ versioned: false, system: { id: {} } }), /system に id は書けません.*versioned の表だけ/);
  assert.throws(open({ system: { id: { generate: 'serial' } } }), /generate「serial」は uuid・sequential・none のどれか/);
  assert.throws(open({ system: { id: { type: 'number' } } }), /type は、generate が none のときだけ/);
  assert.throws(open({ system: { id: { generate: 'none', type: 'date' } } }), /type「date」は id か number/);
  assert.throws(open({ columns: [{ key: 'a', name: 'version', type: 'text' }] }), /見出しが、ほかの列と同じです（version）/);
});

test('gssdbWithSpreadsheet_: fn の間だけ既定のスプレッドシートを差し替える（失敗しても元に戻す）', () => {
  const other = new FakeSpreadsheet('TEMP_ID', '一時的なスプレッドシート');
  const { c, active } = boot({ prepare: false, others: [other] });
  assert.equal(c.gssdbCurrentSpreadsheet_(), active);
  c.gssdbWithSpreadsheet_(other, () => {
    assert.equal(c.gssdbCurrentSpreadsheet_(), other);
    c.prepareDb_();
    c.tables_().TASK.insertMany([{ title: '検証' }]);
  });
  assert.equal(c.gssdbCurrentSpreadsheet_(), active);
  assert.equal(active.getSheetByName('tasks'), null, '既定のスプレッドシートには書かない');
  assert.equal(c.tables_(other).TASK.readAll()[0].title, '検証');
  assert.throws(() => c.gssdbWithSpreadsheet_(other, () => { throw new Error('失敗'); }), /失敗/);
  assert.equal(c.gssdbCurrentSpreadsheet_(), active);
});

test('GssdbError: 利用者に見せてよいエラー（Error の一種。name は GssdbError）', () => {
  const { gas } = boot({ prepare: false });
  const e = gas.get('new GssdbError("メッセージ")');
  assert.ok(e instanceof gas.get('Error'));
  assert.deepEqual([e.name, e.message], ['GssdbError', 'メッセージ']);
});

test('名前の決まり: src/gssdb/ のトップレベルの名前は、gssdb・Gssdb・GSSDB_ で始まる（使う側の名前とぶつからないように）', () => {
  const dir = path.join(ROOT, 'src', 'gssdb');
  const names = fs.readdirSync(dir).filter((f) => f.endsWith('.js')).flatMap((f) =>
    [...fs.readFileSync(path.join(dir, f), 'utf8').matchAll(/^(?:function|class|const|let|var)\s+([A-Za-z_$][\w$]*)/gm)].map((m) => [f, m[1]]));
  assert.ok(names.length > 30, `${names.length} 個`);
  const allowed = /^(gssdb[A-Z]\w*_|gssdb_\w+_|Gssdb[A-Z]\w*|GSSDB_[A-Z0-9_]+)$/;
  assert.deepEqual(names.filter(([, name]) => !allowed.test(name)), []);
  const publicFunctions = names.filter(([, name]) => /^gssdb/.test(name));
  assert.ok(publicFunctions.every(([, name]) => name.endsWith('_')), '関数は末尾を _ にする（google.script.run から呼べないように）');
});

test('読み込み順に頼らない: src/gssdb/ のファイルをどの順に読み込んでも動く（トップレベルでほかのファイルのものを使わない）', () => {
  for (const order of [(files) => [...files].reverse(), (files) => [...files].sort((a, b) => a.length - b.length || b.localeCompare(a))]) {
    const { t } = boot({ order });
    t.TASK.insertMany([{ title: 'a' }]);
    assert.equal(t.TASK.readAll().length, 1);
  }
});

test('版: GSSDB_VERSION・package-lock.json の版は package.json の version と同じ', () => {
  const { gas } = boot({ prepare: false });
  const { version } = require('../package.json');
  const lock = require('../package-lock.json');
  assert.equal(gas.get('GSSDB_VERSION'), version);
  assert.deepEqual([lock.version, lock.packages[''].version], [version, version], 'npm install で package-lock.json の版をそろえる');
  assert.ok(plain(gas.files).every((f) => f.startsWith('gssdb/')), 'src/ には gssdb/ だけを置く（使う側に写すのはこのフォルダ）');
});
