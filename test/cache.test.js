/**
 * マスタのキャッシュ（cache.js）: 読むたびにマスタのシートを読まないこと、キャッシュが消えるとき、キャッシュが古い・使えないときの動き。
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { boot, plain } = require('./helpers/boot');

function setup(scriptProperties = {}) {
  const app = boot({ scriptProperties });
  const { t, active } = app;
  t.PERSON.insertMany([{ person: '山田', active: true, sortOrder: 1 }, { person: '佐藤', active: true, sortOrder: 2 }]);
  t.STATUS.insertMany([{ status: 'Pending', active: true, sortOrder: 1 }, { status: 'Discarded', active: true, sortOrder: 2 }]);
  t.TASK.insertMany([{ id: 't1', title: 'タスク1' }]);
  /** マスタのシートの最後に行を足す（人が直接。キャッシュは消えない） */
  const appendMaster = (sheetName, byHeader) => {
    const sheet = active.getSheetByName(sheetName);
    const values = sheet.dump();
    for (const [header, value] of Object.entries(byHeader)) sheet.setCell(values.length + 1, values[0].indexOf(header) + 1, value);
  };
  /** 新しく開いた表で、まとめて読んだときの読み込みの回数 */
  const loadCount = (pick) => {
    const f = app.fresh();
    const { batchGets } = app.count(() => app.c.gssdbLoad_(pick(f)));
    return { f, batchGets };
  };
  return { ...app, appendMaster, loadCount };
}

/** キャッシュに入っている表（シート名） */
const cachedSheets = (cache) => [...cache.store.keys()].map((k) => k.replace(/^.*:/, '')).sort();

test('マスタを読むとキャッシュに入り、そのあとはマスタのシートを読まない（versioned の表と cached: false の表は入れない）', () => {
  const { loadCount, cache } = setup();
  const first = loadCount((f) => [f.TASK, f.PERSON, f.STATUS, f.NOTICE]);
  assert.equal(first.batchGets, 1);
  assert.deepEqual(cachedSheets(cache), ['people', 'statuses']);
  const second = loadCount((f) => [f.PERSON, f.STATUS]);
  assert.equal(second.batchGets, 0, 'キャッシュから読む');
  assert.deepEqual(plain(second.f.PERSON.readAll().map((p) => p.person)), ['山田', '佐藤']);
  assert.equal(loadCount((f) => [f.TASK, f.PERSON, f.STATUS]).batchGets, 1, 'キャッシュに無い表だけを読む');
  assert.equal(loadCount((f) => [f.NOTICE]).batchGets, 1, 'cached: false の表は毎回読む');
});

test('versioned の表は cached: true にできない（開くときに Error）。cached: false はそのまま開ける', () => {
  const { c, gas } = boot({ prepare: false });
  const db = gas.get('SAMPLE_DB');
  const open = (patch) => c.gssdbOpen_({ ...db, tables: { X: { ...db.tables.TASK, ...patch } } });
  assert.throws(() => open({ cached: true }), /表「tasks」: versioned の表はキャッシュできません（cached を外してください）/);
  assert.doesNotThrow(() => open({ cached: false }));
});

test('キャッシュのキーは、定義の prefix・スプレッドシートの ID・シート名', () => {
  const { loadCount, cache } = setup();
  loadCount((f) => [f.PERSON]);
  assert.deepEqual([...cache.store.keys()], ['sample:master:v1:TARGET_ID:people']);
});

test('定義の cache.enabled が false を返すとき（スクリプトプロパティ SAMPLE_CACHE=off）は、キャッシュを使わない', () => {
  const { loadCount, cache } = setup({ SAMPLE_CACHE: 'off' });
  assert.equal(loadCount((f) => [f.PERSON]).batchGets, 1);
  assert.equal(cache.store.size, 0);
  assert.equal(loadCount((f) => [f.PERSON]).batchGets, 1);
});

test('readAll・get もキャッシュを使う', () => {
  const { fresh, count } = setup();
  fresh().STATUS.readAll();
  assert.equal(count(() => fresh().STATUS.readAll()).batchGets, 0);
});

test('人がマスタに値を足した直後（キャッシュが古い）でも、reloadIfCached でシートから読み直せる。キャッシュも新しくなる', () => {
  const { loadCount, appendMaster, count } = setup();
  loadCount((f) => [f.STATUS]);
  appendMaster('statuses', { 'status': 'Waiting', 'active': true, 'sort_order': 3 });
  const { f } = loadCount((x) => [x.STATUS]);
  assert.ok(!f.STATUS.readAll().some((s) => s.status === 'Waiting'), 'キャッシュは古いまま');
  const reload = count(() => f.STATUS.reloadIfCached());
  assert.deepEqual([reload.result, reload.batchGets], [true, 1]);
  assert.ok(f.STATUS.readAll().some((s) => s.status === 'Waiting'));
  const again = loadCount((x) => [x.STATUS]);
  assert.equal(again.batchGets, 0);
  assert.deepEqual(plain(again.f.STATUS.readAll().map((s) => s.status)), ['Pending', 'Discarded', 'Waiting'], 'キャッシュも新しくなる');
  assert.equal(again.f.STATUS.reloadIfCached(), true);
  assert.equal(again.f.STATUS.reloadIfCached(), false, 'シートから読んだあとは読み直さない');
});

test('キャッシュから読んでいない表の reloadIfCached は、読み直さない', () => {
  const { fresh, count } = setup({ SAMPLE_CACHE: 'off' });
  const f = fresh();
  f.STATUS.readAll();
  const { result, batchGets } = count(() => f.STATUS.reloadIfCached());
  assert.deepEqual([result, batchGets], [false, 0]);
});

test('フレームワークがその表に書いたら（追加・全件の書き換え・行の更新・削除）、その表のキャッシュだけを消す', () => {
  const { loadCount, fresh, c, cache } = setup();
  const load = () => loadCount((f) => [f.PERSON, f.STATUS]);
  load();
  fresh().STATUS.insertMany([{ status: 'Waiting', active: true, sortOrder: 3 }]);
  assert.deepEqual(cachedSheets(cache), ['people'], 'ほかのマスタは消さない');
  load();
  fresh().PERSON.replaceAll([{ person: '鈴木', active: true, sortOrder: 1 }]);
  assert.deepEqual(cachedSheets(cache), ['statuses']);
  const { f } = load();
  assert.deepEqual(plain(f.PERSON.readAll().map((p) => p.person)), ['鈴木']);
  const g = fresh();
  g.STATUS.updateMasterRows([{ row: g.STATUS.readAll()[0]._row, changes: { active: false } }]);
  assert.deepEqual(cachedSheets(cache), ['people']);
  load();
  const h = fresh();
  h.PERSON.readAll();
  c.gssdbDeleteRecords_([{ table: h.PERSON, records: h.PERSON.readAll() }]);
  assert.deepEqual(cachedSheets(cache), ['statuses']);
});

test('削除の行は、キャッシュには読んだ値のまま入れ、キャッシュから読むときも飛ばす', () => {
  const { loadCount, fresh, c, cache } = setup();
  const f = fresh();
  c.gssdbDeleteRecords_([{ table: f.PERSON, records: f.PERSON.readAll().filter((p) => p.person === '佐藤') }]);
  loadCount((x) => [x.PERSON]);
  const key = [...cache.store.keys()].find((k) => k.endsWith(':people'));
  assert.equal(JSON.parse(cache.store.get(key)).length, 3, '見出しと 2 行');
  const { f: g, batchGets } = loadCount((x) => [x.PERSON]);
  assert.equal(batchGets, 0);
  assert.deepEqual(plain(g.PERSON.readAll().map((p) => p.person)), ['山田']);
});

test('gssdbClearCache_: 渡した表のうち、キャッシュする表のキャッシュを消す（gssdbOpen_ の結果をそのまま渡せる）', () => {
  const { loadCount, fresh, c, cache } = setup();
  loadCount((f) => [f.PERSON, f.STATUS]);
  c.gssdbClearCache_([fresh().PERSON, fresh().TASK]);
  assert.deepEqual(cachedSheets(cache), ['statuses']);
  c.gssdbClearCache_(fresh());
  assert.equal(cache.store.size, 0);
});

test('DB の準備は、キャッシュを消す', () => {
  const { loadCount, c, cache } = setup();
  loadCount((f) => [f.PERSON]);
  assert.equal(cache.store.size, 1);
  c.prepareDb_();
  assert.equal(cache.store.size, 0);
});

test('CacheService が使えないときは、シートから読んで動く（遅くなるだけ）', () => {
  const { loadCount, cache } = setup();
  cache.fail = true;
  const { f, batchGets } = loadCount((x) => [x.STATUS]);
  assert.equal(batchGets, 1);
  assert.equal(f.STATUS.readAll().length, 2);
  f.STATUS.insertMany([{ status: 'Waiting' }]);   // 消せなくても書ける
  assert.equal(loadCount((x) => [x.STATUS]).batchGets, 1);
});

test('キャッシュの値の見出しが合わない（列を足した直後など）・壊れているときは、シートから読み直す', () => {
  const { loadCount, cache } = setup();
  loadCount((f) => [f.STATUS]);
  const key = [...cache.store.keys()].find((k) => k.endsWith(':statuses'));
  cache.store.set(key, JSON.stringify([['古い見出し'], ['x']]));
  let read = loadCount((f) => [f.STATUS]);
  assert.equal(read.batchGets, 1);
  assert.deepEqual(plain(read.f.STATUS.readAll().map((s) => s.status)), ['Pending', 'Discarded']);
  cache.store.set(key, '{壊れた');
  read = loadCount((f) => [f.STATUS]);
  assert.equal(read.batchGets, 1);
  assert.equal(read.f.STATUS.readAll().length, 2);
});

test('値が大きすぎてキャッシュに入らないときは、シートから読んで動く', () => {
  const { t, loadCount, cache } = setup();
  t.PERSON.insertMany(Array.from({ length: 2000 }, (_, i) => ({ person: `人${'x'.repeat(50)}${i}`, active: true, sortOrder: i + 3 })));
  const { f, batchGets } = loadCount((x) => [x.PERSON]);
  assert.equal(batchGets, 1);
  assert.equal(f.PERSON.readAll().length, 2002);
  assert.equal(cache.store.size, 0);
});

test('有効期限は 6 時間（CacheService の上限）', () => {
  const { loadCount, cache } = setup();
  loadCount((f) => [f.PERSON, f.STATUS]);
  assert.deepEqual([...new Set(cache.ttl.values())], [21600]);
});
