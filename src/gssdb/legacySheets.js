/**
 * 0.3.x の gss-db が作った隠しシート（目録・索引・DB の更新の記録）を、今の名前・見出し・値に直す（ADR 0013）。
 *
 * 0.3.x の名前のままだと、DB の更新の記録を見失って変更処理をもう一度実行してしまい、目録も読めないため、
 * gssdbPrepareDb_ が、ほかの何よりも先に呼ぶ。直すものが無ければ何もしない（何度実行してもよい）。
 * - 定義でシート名を決めていない（既定の名前の）シートは、0.3.x の既定の名前のシートの名前を変える。
 * - 見出し・値は、定義で決めた名前のシートも直す。索引は名前だけを直す（中身は、DB の準備が続けて作り直す）。
 * - 区画のスプレッドシートの索引も直す（区画が本体でないスプレッドシートにあれば、索引もそこにあるため）。
 */

/**
 * 0.3.x の隠しシート。kind: どのシートか。name: 0.3.x の既定の名前。headers: 0.3.x の見出し → 今の見出し。
 * values: 今の見出しの列ごとの、0.3.x の値 → 今の値
 * @type {ReadonlyArray<{ kind: "catalog"|"index"|"upgrade", name: string, headers: { [legacy: string]: string },
 *   values?: { [column: string]: { [legacy: string]: string } } }>}
 */
const GSSDB_LEGACY_SHEETS = Object.freeze([
  {
    kind: "catalog",
    name: "_目録",
    headers: { "表": "table", "区画": "partition", "スプレッドシート": "spreadsheet_id", "シート": "sheet_name", "状態": "state", "作成日時": "created_at" },
    values: { state: { "書ける": "writable", "読むだけ": "read_only" } },
  },
  {
    kind: "index",
    name: "_索引",
    headers: {},
  },
  {
    kind: "upgrade",
    name: "_DBの更新",
    headers: { "ID": "id", "内容": "description", "実行日時": "applied_at", "実行者": "applied_by" },
  },
]);

/**
 * 0.3.x の隠しシートを、今の名前・見出し・値に直す（スクリプトのロックの中で呼ぶ）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss 本体のスプレッドシート
 * @return {string[]} 結果の行（直したものが無ければ空）
 */
function gssdb_migrateLegacySheets_(def, ss) {
  GSSDB_LEGACY_SHEETS.forEach((legacy) => gssdb_checkLegacyConflict_(def, ss, legacy));   // 途中まで直して止まらないよう、先に確かめる
  const lines = GSSDB_LEGACY_SHEETS.flatMap((legacy) => gssdb_migrateLegacySheet_(def, ss, legacy));
  const index = GSSDB_LEGACY_SHEETS.find((legacy) => legacy.kind === "index");
  for (const id of gssdb_catalogSpreadsheetIds_(def, ss)) {
    if (id !== ss.getId() && index) {
      const other = SpreadsheetApp.openById(id);
      lines.push(...gssdb_migrateLegacySheet_(def, other, index, `（スプレッドシート「${other.getName()}」）`));
    }
  }
  if (lines.length) SpreadsheetApp.flush();   // このあと Sheets API で読むので、直した見出しを反映しておく
  return lines;
}

/**
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {typeof GSSDB_LEGACY_SHEETS[number]} legacy
 * @param {string} [where] 結果の行で、シート名のあとに出すもの（本体でないスプレッドシートのとき）
 * @return {string[]}
 */
function gssdb_migrateLegacySheet_(def, ss, legacy, where = "") {
  const old = gssdb_checkLegacyConflict_(def, ss, legacy);
  const { name } = gssdb_legacyTarget_(def, legacy.kind);
  let sheet = ss.getSheetByName(name);
  const changes = [];
  if (!sheet && old) {
    old.setName(name);
    sheet = old;
    changes.push(`名前（「${legacy.name}」から）`);
  }
  if (!sheet || sheet.getLastColumn() < 1) {
    return changes.length ? [`${name}${where}: 0.3.x の形から直しました（${changes.join("・")}）`] : [];
  }
  // 行が多いことがあるので、見出しの行と、値を直す列だけを読む
  const before = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const headers = before.map((v) => {
    const text = gssdb_normalizeHeader_(v);
    return Object.prototype.hasOwnProperty.call(legacy.headers, text) ? legacy.headers[text] : v;
  });
  if (headers.some((h, i) => h !== before[i])) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    changes.push("見出し");
  }
  for (const [column, map] of Object.entries(legacy.values || {})) {
    const at = headers.map(gssdb_normalizeHeader_).indexOf(column);
    if (at < 0 || sheet.getLastRow() < 2) continue;
    const range = sheet.getRange(2, at + 1, sheet.getLastRow() - 1, 1);
    const cells = range.getValues();
    const fixed = cells.map(([v]) => {
      const text = String(v ?? "").trim();
      return [Object.prototype.hasOwnProperty.call(map, text) ? map[text] : v];
    });
    if (fixed.some((c, i) => c[0] !== cells[i][0])) {
      range.setValues(fixed);
      changes.push(`${column} の値`);
    }
  }
  return changes.length ? [`${name}${where}: 0.3.x の形から直しました（${changes.join("・")}）`] : [];
}

/**
 * 0.3.x の既定の名前のシート（名前を変えるもの）。今の名前のシートもあれば GssdbError
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {typeof GSSDB_LEGACY_SHEETS[number]} legacy
 * @return {GoogleAppsScript.Spreadsheet.Sheet|null} 名前を変えるシート（無い・定義で名前を決めていれば null）
 */
function gssdb_checkLegacyConflict_(def, ss, legacy) {
  const { name, custom } = gssdb_legacyTarget_(def, legacy.kind);
  const old = custom || name === legacy.name ? null : ss.getSheetByName(legacy.name);
  if (old && ss.getSheetByName(name)) {
    throw new GssdbError(`シート「${legacy.name}」と「${name}」の両方があります（スプレッドシート「${ss.getName()}」）。`
      + `「${legacy.name}」の行を「${name}」に移してから、「${legacy.name}」を消してください。`);
  }
  return old;
}

/**
 * 今のシート名と、定義でその名前を決めているか
 * @param {GssdbDef} def
 * @param {"catalog"|"index"|"upgrade"} kind
 * @return {{ name: string, custom: boolean }}
 */
function gssdb_legacyTarget_(def, kind) {
  if (kind === "catalog") return { name: gssdb_catalogSheetName_(def), custom: !!def.catalogSheetName };
  if (kind === "index") return { name: gssdb_indexSheetName_(def), custom: !!def.indexSheetName };
  return { name: gssdb_upgradeSheetName_(def), custom: !!def.upgradeSheetName };
}

/**
 * 目録にある、区画のスプレッドシートの ID（目録のシートが無ければ空）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {string[]}
 */
function gssdb_catalogSpreadsheetIds_(def, ss) {
  const sheet = ss.getSheetByName(gssdb_catalogSheetName_(def));
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getDataRange().getValues();
  const at = values[0].map(gssdb_normalizeHeader_).indexOf(GSSDB_CATALOG_HEADERS[2]);
  if (at < 0) return [];
  return [...new Set(values.slice(1).map((r) => String(r[at] ?? "").trim()).filter(Boolean))];
}
