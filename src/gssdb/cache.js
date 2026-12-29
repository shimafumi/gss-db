/**
 * マスタのキャッシュ。
 *
 * マスタ（versioned でない表）は変更が少ないので、Sheets API で読んだ値を CacheService（スクリプトのキャッシュ。
 * 利用者全員で共有）に置き、保存のたびにマスタのシートを読まないようにする。定義の cached: false で外せる。
 * versioned の表は置かない（cached: true は GssdbTable を作るときに Error。ADR 0010）。
 *
 * - 読み込み（gssdbLoad_）: キャッシュにあればそれを使い、無ければ Sheets API で読んでキャッシュに入れる。
 *   キャッシュには Sheets API で読んだ値（見出しの行を含む 2 次元配列。削除の行も含む）をそのまま入れ、
 *   レコードへの変換（削除の行を飛ばすのも）は同じ処理を通す。
 * - キャッシュが消えるとき（人がシートを変えても自動では消えない。トリガーは仕組みが複雑になるので使わない）:
 *   1. 使う側が gssdbClearCache_ を呼んだとき（管理者がマスタのシートを変えたら、メニューなどから呼ぶ）
 *   2. フレームワークがその表に書いたとき（追加・全件の書き換え・行の更新・削除）と、DB の準備のあと
 *   3. 有効期限（GSSDB_CACHE_SECONDS。CacheService の上限の 6 時間）
 * - キャッシュが古いかもしれないとき（保存の確認で値が見つからないなど）は、table.reloadIfCached() でシートから読み直す。
 * - キャッシュが使えない（CacheService の失敗・値が大きすぎる）ときは、シートから読む（動きは変わらず、遅くなるだけ）。
 */

/** キャッシュの有効期限（秒）。CacheService の上限の 6 時間 */
const GSSDB_CACHE_SECONDS = 21600;

/**
 * 表のキャッシュを消す。キャッシュする表だけを消す（ほかの表は無視する）。区画の表があれば、目録のキャッシュも消す
 * （人が目録のシートを直したとき）
 * @param {GssdbAnyTable[] | GssdbTables} tables gssdbOpen_ の結果をそのまま渡せば、すべての表
 */
function gssdbClearCache_(tables) {
  const all = Array.isArray(tables) ? tables : Object.values(tables);
  const catalogs = new Set(all.filter((t) => t instanceof GssdbPartitionedTable).map((t) => /** @type {GssdbPartitionedTable} */ (t).catalog_));
  catalogs.forEach(gssdb_removeCatalogCache_);
  const list = all.filter((t) => t instanceof GssdbTable && gssdb_isCachedTable_(t));
  if (list.length) gssdb_removeCache_(/** @type {GssdbTable[]} */ (list));
}

/**
 * キャッシュする表か（versioned でなく、定義の cached が false でない表）
 * @param {GssdbTable} table
 */
function gssdb_isCachedTable_(table) {
  return !table.def.versioned && table.def.cached !== false;
}

/**
 * キャッシュを使うか（定義の cache.enabled が false を返せば使わない）
 * @param {GssdbTable} table
 */
function gssdb_cacheEnabled_(table) {
  const enabled = table.dbDef_.cache && table.dbDef_.cache.enabled;
  return enabled ? enabled() !== false : true;
}

/**
 * @param {GssdbTable} table
 * @return {string}
 */
function gssdb_cacheKey_(table) {
  const prefix = (table.dbDef_.cache && table.dbDef_.cache.prefix) || "gssdb:v1:";
  return `${prefix}${table.spreadsheetId_()}:${table.def.sheetName}`;
}

/**
 * キャッシュにある表を、各 GssdbTable に読み込む（1 回の呼び出しでまとめて引く）。
 * @param {GssdbTable[]} tables
 * @return {GssdbTable[]} キャッシュから読み込めた表
 */
function gssdb_loadFromCache_(tables) {
  if (!tables.length) return [];
  const keys = tables.map(gssdb_cacheKey_);
  let got;
  try {
    got = CacheService.getScriptCache().getAll(keys) || {};
  } catch (e) {
    console.warn(`マスタのキャッシュを読めませんでした（シートから読みます）: ${e.message}`);
    return [];
  }
  const loaded = [];
  tables.forEach((table, i) => {
    const text = got[keys[i]];
    if (!text) return;
    try {
      table.loadValues_(JSON.parse(text));
      table.fromCache_ = true;
      loaded.push(table);
    } catch (e) {
      // 壊れている・見出しが合わない（列を足した直後など）ときは、シートから読み直す
      table.clearCache();
    }
  });
  return loaded;
}

/**
 * Sheets API で読んだ値をキャッシュに入れる
 * @param {[GssdbTable, any[][]][]} entries
 */
function gssdb_saveToCache_(entries) {
  if (!entries.length) return;
  /** @type {{ [key: string]: string }} */
  const map = {};
  for (const [table, values] of entries) {
    map[gssdb_cacheKey_(table)] = JSON.stringify(values);
  }
  try {
    CacheService.getScriptCache().putAll(map, GSSDB_CACHE_SECONDS);
  } catch (e) {
    console.warn(`マスタをキャッシュに入れられませんでした（次もシートから読みます）: ${e.message}`);
  }
}

/**
 * @param {GssdbTable[]} tables
 */
function gssdb_removeCache_(tables) {
  try {
    CacheService.getScriptCache().removeAll(tables.map(gssdb_cacheKey_));
  } catch (e) {
    console.warn(`マスタのキャッシュを消せませんでした（有効期限で消えます）: ${e.message}`);
  }
}
