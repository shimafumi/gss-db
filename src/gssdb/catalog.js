/**
 * 目録。区画の表（定義に partition がある表）の区画ごとに、場所（スプレッドシート・シート）と状態を 1 行で持つ。
 *
 * - 本体のスプレッドシートの隠しシート（定義の catalogSheetName。既定「_gssdb_catalog」）に置く。
 * - CacheService にも置く（キーは cache.prefix ＋ 本体の ID ＋ 目録のシート名）。区画を作ったとき・gssdbClearCache_・
 *   DB の準備のあとに消す。1 回の実行の中では、gssdbOpen_ の結果の中で 1 つの目録を共有する。
 * - 状態（state の列）は writable か read_only。人が目録で書き換えてよい（打ち間違いで書けるようにならないよう、ほかの値は GssdbError）。
 * - シート名・見出し・状態の値は、RDB に移しやすいよう英語の snake_case にする（ADR 0013）。
 * - 行ごとにスプレッドシートを持つので、過去の区画を別のスプレッドシートへ移すこと・目録から view を作り直すことを、あとで足せる。
 */

/** 目録の見出し */
const GSSDB_CATALOG_HEADERS = Object.freeze(["table", "partition", "spreadsheet_id", "sheet_name", "state", "created_at"]);

/** 区画の状態（目録の state の列の値） */
const GSSDB_PARTITION_STATES = Object.freeze({ writable: "writable", readOnly: "read_only" });

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ table: string, key: string, spreadsheetId: string, sheetName: string, readOnly: boolean }} GssdbCatalogEntry
 *   目録の 1 行。table: 表の定義の sheetName。key: 区画のキー
 * @typedef {{ spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet, dbDef: GssdbDef, entries: GssdbCatalogEntry[]|null,
 *   spreadsheets: Map<string, GoogleAppsScript.Spreadsheet.Spreadsheet> }} GssdbCatalog
 *   gssdbOpen_ の結果の中で共有する目録。entries: この実行の中で読んだ行（読んでいなければ null）。spreadsheets: 開いたスプレッドシート
 */

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet 本体のスプレッドシート
 * @param {GssdbDef} dbDef
 * @return {GssdbCatalog}
 */
function gssdb_newCatalog_(spreadsheet, dbDef) {
  return { spreadsheet, dbDef, entries: null, spreadsheets: new Map() };
}

/**
 * @param {GssdbDef} def
 * @return {string}
 */
function gssdb_catalogSheetName_(def) {
  return def.catalogSheetName || "_gssdb_catalog";
}

/**
 * 区画の表がある定義か
 * @param {GssdbDef} def
 */
function gssdb_hasPartitions_(def) {
  return Object.values(def.tables).some((t) => !!t.partition);
}

/**
 * 目録の行（この実行の中で読んでいなければ、キャッシュかシートから読む）
 * @param {GssdbCatalog} catalog
 * @param {{ noCache?: boolean }} [options] noCache: キャッシュ・読んだ内容を使わず、シートから読み直す（区画を作るときなど）
 * @return {GssdbCatalogEntry[]}
 */
function gssdb_loadCatalog_(catalog, { noCache = false } = {}) {
  if (catalog.entries && !noCache) {
    return catalog.entries;
  }
  const useCache = gssdb_catalogCacheEnabled_(catalog);
  if (useCache && !noCache) {
    const text = gssdb_getCatalogCache_(catalog);
    if (text) {
      try {
        catalog.entries = gssdb_parseCatalog_(catalog, JSON.parse(text));
        return catalog.entries;
      } catch (e) {
        // 壊れている・見出しが合わないときは、シートから読み直す
      }
    }
  }
  const values = gssdb_readCatalogSheet_(catalog);
  catalog.entries = gssdb_parseCatalog_(catalog, values);
  if (useCache) {
    try {
      CacheService.getScriptCache().put(gssdb_catalogCacheKey_(catalog), JSON.stringify(values), GSSDB_CACHE_SECONDS);
    } catch (e) {
      console.warn(`目録をキャッシュに入れられませんでした（次もシートから読みます）: ${e.message}`);
    }
  }
  return catalog.entries;
}

/**
 * 目録に区画の行を足す（スクリプトのロックの中で、目録をシートから読み直したあとに呼ぶ）。キャッシュを消す
 * @param {GssdbCatalog} catalog
 * @param {{ table: string, key: string, spreadsheetId: string, sheetName: string }} entry
 * @return {GssdbCatalogEntry}
 */
function gssdb_appendCatalogEntry_(catalog, entry) {
  const name = gssdb_catalogSheetName_(catalog.dbDef);
  const row = [entry.table, entry.key, entry.spreadsheetId, entry.sheetName, GSSDB_PARTITION_STATES.writable, gssdbDateToSerial_(new Date())];
  gssdb_callSheetsApi_([], () => Sheets.Spreadsheets.Values.append(
    { values: [row] }, catalog.spreadsheet.getId(), `${gssdbQuoteSheetName_(name)}!A1`,
    { valueInputOption: "RAW", insertDataOption: "OVERWRITE" }));
  gssdb_removeCatalogCache_(catalog);
  /** @type {GssdbCatalogEntry} */
  const added = { ...entry, readOnly: false };
  catalog.entries = [...(catalog.entries || []), added];
  return added;
}

/**
 * 目録の行のスプレッドシート（本体でなければ openById で開き、この実行の中では使い回す）
 * @param {GssdbCatalog} catalog
 * @param {string} spreadsheetId
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function gssdb_catalogSpreadsheet_(catalog, spreadsheetId) {
  if (spreadsheetId === catalog.spreadsheet.getId()) {
    return catalog.spreadsheet;
  }
  if (!catalog.spreadsheets.has(spreadsheetId)) {
    catalog.spreadsheets.set(spreadsheetId, SpreadsheetApp.openById(spreadsheetId));
  }
  return catalog.spreadsheets.get(spreadsheetId);
}

/**
 * @param {GssdbCatalog} catalog
 */
function gssdb_removeCatalogCache_(catalog) {
  try {
    CacheService.getScriptCache().removeAll([gssdb_catalogCacheKey_(catalog)]);
  } catch (e) {
    console.warn(`目録のキャッシュを消せませんでした（有効期限で消えます）: ${e.message}`);
  }
}

/**
 * 目録のシート（無ければ作って隠す）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {boolean} 作ったか
 */
function gssdb_ensureCatalogSheet_(def, ss) {
  return gssdb_ensureHiddenSheet_(ss, gssdb_catalogSheetName_(def), GSSDB_CATALOG_HEADERS, { created_at: GSSDB_DATE_FORMATS.datetime });
}

/**
 * @param {GssdbCatalog} catalog
 * @return {any[][]}
 */
function gssdb_readCatalogSheet_(catalog) {
  const name = gssdb_catalogSheetName_(catalog.dbDef);
  try {
    return gssdb_batchGetValues_(catalog.spreadsheet.getId(), [gssdbQuoteSheetName_(name)])[0];
  } catch (e) {
    if (!catalog.spreadsheet.getSheetByName(name)) {
      throw new GssdbError(`目録のシート「${name}」がありません。${gssdb_prepareHint_(catalog.dbDef)}`);
    }
    throw new Error(`Sheets API の呼び出しに失敗しました（高度なサービス Sheets が有効か確かめてください）: ${e.message}`);
  }
}

/**
 * Sheets API で読んだ目録の値（見出しの行を含む）→ 目録の行。見出しが足りない・状態の値が違う・同じ区画が 2 行あれば GssdbError
 * @param {GssdbCatalog} catalog
 * @param {any[][]} values
 * @return {GssdbCatalogEntry[]}
 */
function gssdb_parseCatalog_(catalog, values) {
  const name = gssdb_catalogSheetName_(catalog.dbDef);
  const headers = (values[0] || []).map(gssdb_normalizeHeader_);
  const at = GSSDB_CATALOG_HEADERS.map((h) => headers.indexOf(h));
  const missing = GSSDB_CATALOG_HEADERS.filter((h, i) => at[i] < 0);
  if (missing.length) {
    throw new GssdbError(`目録のシート「${name}」に列がありません: ${missing.join("、")}。`);
  }
  const [table, key, spreadsheetId, sheetName, state] = at;
  /** @type {GssdbCatalogEntry[]} */
  const entries = [];
  const seen = new Set();
  for (let i = 1; i < values.length; i++) {
    const row = gssdb_padRow_(values[i], headers.length).map((v) => String(v ?? "").trim());
    if (row.every((v) => v === "")) continue;
    const where = `目録のシート「${name}」の ${i + 1} 行目`;
    if (![table, key, spreadsheetId, sheetName].every((c) => row[c])) {
      throw new GssdbError(`${where}: ${GSSDB_CATALOG_HEADERS.slice(0, 4).join("・")} のどれかが空です。`);
    }
    if (row[state] !== GSSDB_PARTITION_STATES.writable && row[state] !== GSSDB_PARTITION_STATES.readOnly) {
      throw new GssdbError(`${where}: state「${row[state]}」は「${GSSDB_PARTITION_STATES.writable}」か「${GSSDB_PARTITION_STATES.readOnly}」にしてください。`);
    }
    const id = `${row[table]}\n${row[key]}`;
    if (seen.has(id)) {
      throw new GssdbError(`${where}: 表「${row[table]}」の区画「${row[key]}」が 2 行あります。`);
    }
    seen.add(id);
    entries.push({ table: row[table], key: row[key], spreadsheetId: row[spreadsheetId], sheetName: row[sheetName],
      readOnly: row[state] === GSSDB_PARTITION_STATES.readOnly });
  }
  return entries;
}

/**
 * @param {GssdbCatalog} catalog
 * @return {string}
 */
function gssdb_catalogCacheKey_(catalog) {
  const prefix = (catalog.dbDef.cache && catalog.dbDef.cache.prefix) || "gssdb:v1:";
  return `${prefix}${catalog.spreadsheet.getId()}:${gssdb_catalogSheetName_(catalog.dbDef)}`;
}

/**
 * 目録をキャッシュに置くか（定義の cache.enabled が false を返せば置かない）
 * @param {GssdbCatalog} catalog
 */
function gssdb_catalogCacheEnabled_(catalog) {
  const enabled = catalog.dbDef.cache && catalog.dbDef.cache.enabled;
  return enabled ? enabled() !== false : true;
}

/**
 * @param {GssdbCatalog} catalog
 * @return {string|null}
 */
function gssdb_getCatalogCache_(catalog) {
  try {
    return CacheService.getScriptCache().get(gssdb_catalogCacheKey_(catalog));
  } catch (e) {
    console.warn(`目録のキャッシュを読めませんでした（シートから読みます）: ${e.message}`);
    return null;
  }
}
