/**
 * シートの形とデータの変更（一般的な Web アプリの migration（Django・Flyway など）と同じしくみ）。
 *
 * - 定義の tables は今の形だけを表す。シート名・見出しの名前の変更、初期値の追加・変更・削除など、今あるシートを書き換える変更は、
 *   定義を変えたうえで、定義の upgrades（GssdbUpgrade の一覧）の最後に変更処理を足す。
 *   id は「作った日時 + 内容」（例: "20261210-1000-rename-xxx"）。前と後の名前は処理の中に書く。一度足した処理は変えない。
 *   列・空の表を足すだけなら要らない（DB の準備 gssdbPrepareDb_ が足す）。
 *   run には ctx も渡す。
 *   - ctx.sheetsOf(シート名): 表のシート。区画の表は全部の区画のシートで、全部に同じ変更をする。
 *   - ctx.renameTable(前の名前, 後の名前): 表のシート名を変える（区画の表は、目録と全部の区画のシートも。
 *     索引の行のシート名・採番の記録の表の名前も直す）。
 *   - ctx.createTable(表の定義, 初期値): 初期値のある表を足す。
 * - 新しいスプレッドシートも、基準（baseline.js）から同じ処理を順に当てる。
 * - 実行した処理の id は、スプレッドシートの隠しシート（定義の upgradeSheetName。既定「_gssdb_upgrades」）に記録する
 *   （スクリプトプロパティには置かない: 検証の一時的なスプレッドシートと区別できないため）。
 * - 実行するのは DB の準備（gssdbPrepareDb_。setup.js）。実行していない処理だけを順に実行する。push のあとすぐに、管理者が実行する
 *   （実行するまでは、シート・列が合わずにエラーになることがある）。
 * - 処理が増えたら、基準にまとめる（baseline.js）。
 */

/** 記録のシートの見出し */
const GSSDB_UPGRADE_HEADERS = Object.freeze(["id", "description", "applied_at", "applied_by"]);

/**
 * 実行していない変更処理を順に実行して、1 件ずつ記録する（DB の準備の中で、スクリプトのロックの中で呼ぶ）。
 * 失敗したら、それより前の処理だけが記録に残る（直してからやり直すと、失敗した処理から実行する）。
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {string[]} 結果の行
 */
function gssdb_applyUpgrades_(def, ss) {
  const pending = gssdbPendingUpgrades_(def, ss);
  const lines = [pending.length ? `DB の更新を ${pending.length} 件実行しました` : "実行する DB の更新はありません（すべて実行済み）"];
  // 区画の表の名前。区画がまだ無い表は目録に行が無く、シート名を間違えたのと見分けられないので、定義と基準から集めておく
  const partitioned = new Set([...Object.values((def.baseline && def.baseline.tables) || {}), ...Object.values(def.tables)]
    .filter((t) => t.partition).map((t) => t.sheetName));
  /** @type {GssdbUpgradeContext} */
  const ctx = {
    sheetsOf: (name) => gssdb_sheetsOf_(def, ss, name, partitioned),
    renameTable: (from, to) => gssdb_renameTable_(def, ss, from, to, partitioned),
    createTable: (tableDef, rows = []) => {
      if (tableDef.partition) partitioned.add(tableDef.sheetName);
      return gssdb_createTables_(def, ss, { TABLE: tableDef }, { TABLE: rows });
    },
  };
  for (const upgrade of pending) {
    const detail = upgrade.run(ss, ctx) || [];
    SpreadsheetApp.flush();
    gssdb_recordUpgrade_(def, ss, upgrade);
    lines.push(`${upgrade.id}: ${upgrade.description}`, ...detail.map((x) => `  ${x}`));
  }
  return lines;
}

/**
 * 表のシート（ctx.sheetsOf）。区画の表は、目録にある全部の区画のシート（目録はシートから読み直す）。
 * 呼ぶたびに開き直す（前の変更処理でシート名が変わっていてもよいように）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name その変更の時点の表のシート名（今の定義の tables のキーでもよい）
 * @param {Set<string>} partitioned 区画の表の名前
 * @return {GoogleAppsScript.Spreadsheet.Sheet[]}
 */
function gssdb_sheetsOf_(def, ss, name, partitioned) {
  const table = Object.prototype.hasOwnProperty.call(def.tables, name) ? gssdbOpen_(def, ss)[name] : null;
  if (table) return table instanceof GssdbPartitionedTable ? table.sheets_() : [table.sheet_()];
  const catalog = gssdb_newCatalog_(ss, def);
  const entries = ss.getSheetByName(gssdb_catalogSheetName_(def))
    ? gssdb_loadCatalog_(catalog, { noCache: true }).filter((entry) => entry.table === name) : [];
  if (entries.length) {
    return entries.map((entry) => gssdb_existingSheet_(gssdb_catalogSpreadsheet_(catalog, entry.spreadsheetId), entry.sheetName));
  }
  return partitioned.has(name) && !ss.getSheetByName(name) ? [] : [gssdb_existingSheet_(ss, name)];
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name
 * @return {GoogleAppsScript.Spreadsheet.Sheet} 無ければ GssdbError
 */
function gssdb_existingSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new GssdbError(`シート「${name}」がありません。`);
  return sheet;
}

/**
 * 表のシート名を from から to に変える（ctx.renameTable）。区画の表（目録に from の行がある表）は、目録の table・sheet_name と、
 * 全部の区画のシート（「from_キー」のものは「to_キー」に。人が付けた名前のものはそのまま）を変える。
 * シートがあるスプレッドシートの索引の行のシート名と、採番の記録の表の名前も直す。
 * 目録に from の行が無い区画の表（区画がまだ無い）は、変えるシートが無いので、採番の記録だけを直す。
 * 途中で失敗してやり直しても続きから変えられるよう、from が無く to があるシートは変え終えたものとする
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} from
 * @param {string} to
 * @param {Set<string>} partitioned 区画の表の名前。変えた後の名前を足す
 * @return {string[]} 結果の行
 */
function gssdb_renameTable_(def, ss, from, to, partitioned) {
  if (!from || !to || from === to) {
    throw new Error(`renameTable: 前と後のシート名を、違う名前で渡してください（${from} → ${to}）。`);
  }
  const catalogSheet = ss.getSheetByName(gssdb_catalogSheetName_(def));
  const catalog = catalogSheet ? catalogSheet.getDataRange().getValues() : [];
  const headers = (catalog[0] || []).map(gssdb_normalizeHeader_);
  const [tableAt, keyAt, spreadsheetIdAt, sheetNameAt] = GSSDB_CATALOG_HEADERS.map((h) => headers.indexOf(h));
  const rows = catalog.flatMap((row, i) => (i > 0 && tableAt >= 0 && String(row[tableAt]).trim() === from ? [i] : []));
  if (!rows.length) {
    // 区画に移す前の 1 つのシートがあれば、区画の無い表と同じに変える
    const known = partitioned.has(from) || partitioned.has(to);
    if (known) partitioned.add(to);   // このあとの処理が、もう一度名前を変えることがある
    const noSheets = known && tableAt >= 0 && !ss.getSheetByName(from) && !ss.getSheetByName(to);
    if (!noSheets) {
      gssdb_renameSheet_(ss, from, to);
      gssdb_renameInSheet_(ss, gssdb_indexSheetName_(def), GSSDB_INDEX_HEADERS[0], from, to);
    }
    // 採番の記録の行は、区画が無くても DB の準備が作っている
    gssdb_renameInSheet_(ss, gssdb_sequenceSheetName_(def), GSSDB_SEQUENCE_HEADERS[0], from, to);
    SpreadsheetApp.flush();   // このあと使う側が Sheets API で読むことがあるので、変えた名前を反映しておく
    return [noSheets ? `${from} → ${to}: 目録に表「${from}」の区画が無いので、変えるシートはありません` : `${from} → ${to}: シート名を変えました`];
  }
  if ([keyAt, spreadsheetIdAt, sheetNameAt].some((at) => at < 0)) {
    throw new GssdbError(`目録のシート「${gssdb_catalogSheetName_(def)}」に列がありません: ${GSSDB_CATALOG_HEADERS.join("、")} が要ります。`);
  }
  // 目録より先に直す（目録の行をすべて直したあとに失敗すると、やり直したときに区画の表と分からず、ここに来ないため）
  gssdb_renameInSheet_(ss, gssdb_sequenceSheetName_(def), GSSDB_SEQUENCE_HEADERS[0], from, to);
  const lines = [];
  for (const i of rows) {
    const key = String(catalog[i][keyAt]).trim();
    const id = String(catalog[i][spreadsheetIdAt]).trim();
    const before = String(catalog[i][sheetNameAt]).trim();
    const after = before === `${from}_${key}` ? `${to}_${key}` : before;
    const target = id === ss.getId() ? ss : SpreadsheetApp.openById(id);
    if (after !== before) {
      gssdb_renameSheet_(target, before, after);
      gssdb_renameInSheet_(target, gssdb_indexSheetName_(def), GSSDB_INDEX_HEADERS[0], before, after);
    }
    catalogSheet.getRange(i + 1, tableAt + 1).setValues([[to]]);
    catalogSheet.getRange(i + 1, sheetNameAt + 1).setValues([[after]]);
    lines.push(`${before} → ${after}: 区画「${key}」のシート名を変えました`);
  }
  SpreadsheetApp.flush();   // このあと Sheets API で目録を読む（ctx.sheetsOf）ので、書き換えた目録を反映しておく
  return [`${gssdb_catalogSheetName_(def)}: 表「${from}」を「${to}」にしました（区画 ${rows.length} 件）`, ...lines];
}

/**
 * シート名を変える。from が無く to があれば、変え終えたものとする（renameTable のやり直しのため）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} from
 * @param {string} to
 */
function gssdb_renameSheet_(ss, from, to) {
  const sheet = ss.getSheetByName(from);
  const existing = ss.getSheetByName(to);
  if (sheet && existing) {
    throw new GssdbError(`シート「${from}」の名前を「${to}」にできません（「${to}」がすでにあります）。`);
  }
  if (sheet) {
    sheet.setName(to);
  } else if (!existing) {
    throw new GssdbError(`シート「${from}」がありません。`);
  }
}

/**
 * gss-db の隠しシート（索引・採番の記録。あれば）の、表やシートの名前の列が from の行を to にする
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName 隠しシートの名前
 * @param {string} header 名前の列の見出し
 * @param {string} from
 * @param {string} to
 */
function gssdb_renameInSheet_(ss, sheetName, header, from, to) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return;
  const values = sheet.getDataRange().getValues();
  const at = values[0].map(gssdb_normalizeHeader_).indexOf(header);
  if (at < 0) return;   // 見出しが壊れていれば、使うとき・DB の準備でエラーになる
  const column = values.slice(1).map((r) => [String(r[at]).trim() === from ? to : r[at]]);
  sheet.getRange(2, at + 1, column.length, 1).setValues(column);
}

/**
 * 実行していないシートの形の変更（定義の upgrades の順）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [spreadsheet] 省くと既定のスプレッドシート
 * @return {GssdbUpgrade[]}
 */
function gssdbPendingUpgrades_(def, spreadsheet) {
  const applied = gssdb_appliedUpgradeIds_(def, spreadsheet || gssdbCurrentSpreadsheet_());
  return gssdb_upgradesOf_(def).filter((u) => !applied.has(u.id));
}

/**
 * @param {GssdbDef} def
 * @return {GssdbUpgrade[]}
 */
function gssdb_upgradesOf_(def) {
  return def.upgrades ? def.upgrades() : [];
}

/**
 * @param {GssdbDef} def
 * @return {string}
 */
function gssdb_upgradeSheetName_(def) {
  return def.upgradeSheetName || "_gssdb_upgrades";
}

/**
 * 定義の最初の表（あるかどうかで、新しいスプレッドシートかを決める）
 * @param {GssdbDef} def
 * @return {GssdbTableDef}
 */
function gssdb_firstTableDef_(def) {
  const first = Object.values(def.tables)[0];
  if (!first) throw new Error("定義に表がありません。");
  return first;
}

/**
 * 実行したシートの形の変更の id（記録のシートが無ければ空）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Set<string>}
 */
function gssdb_appliedUpgradeIds_(def, ss) {
  const sheet = ss.getSheetByName(gssdb_upgradeSheetName_(def));
  if (!sheet || sheet.getLastRow() < 2) return new Set();
  return new Set(sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().map((r) => String(r[0]).trim()).filter(Boolean));
}

/**
 * 今あるスプレッドシートに、変更の記録のシートを用意する（無ければ作って隠す）。
 * 処理が最初の表のシートを無くしても、今あるスプレッドシートと分かるように、処理より先に作る
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {string} 結果の行
 */
function gssdb_ensureUpgradeSheet_(def, ss) {
  const name = gssdb_upgradeSheetName_(def);
  return `${name}: ${gssdb_ensureHiddenSheet_(ss, name, GSSDB_UPGRADE_HEADERS) ? "作成" : "作成済み"}`;
}

/**
 * シートの形の変更を実行済みとして記録する（記録のシートの最後に足す）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {GssdbUpgrade} upgrade
 */
function gssdb_recordUpgrade_(def, ss, upgrade) {
  const sheet = ss.getSheetByName(gssdb_upgradeSheetName_(def));
  sheet.getRange(sheet.getLastRow() + 1, 1, 1, GSSDB_UPGRADE_HEADERS.length).setValues(gssdb_upgradeRows_(def, [upgrade]));
  SpreadsheetApp.flush();   // 次の処理が途中で止まっても、この処理の記録は残るように
}

/**
 * 記録のシートに書く行（GSSDB_UPGRADE_HEADERS の順）
 * @param {GssdbDef} def
 * @param {GssdbUpgrade[]} upgrades
 * @return {any[][]}
 */
function gssdb_upgradeRows_(def, upgrades) {
  const now = new Date();
  const user = def.currentUser ? def.currentUser() : gssdb_defaultUser_();
  return upgrades.map((u) => [u.id, u.description, now, user]);
}

/** 実行した人（メールアドレスの @ より前） */
function gssdb_defaultUser_() {
  const email = Session.getActiveUser().getEmail();
  return email ? email.split("@")[0] : "（不明なユーザー）";
}
