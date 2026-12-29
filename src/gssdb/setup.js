/**
 * DB の準備（gssdbPrepareDb_）と、索引の作り直し（gssdbRebuildIndexes_）。どちらも管理者が実行する（ADR 0025）。
 *
 * DB の準備は、スプレッドシートを定義の今の形にする。新しいスプレッドシートでも、push のあとでも、これ 1 つを実行する。
 * 何度実行してもよく、途中で止まっても、もう一度実行すれば最後まで終わる。次の順に、全部をスクリプトのロックの中で行う。
 * 1. 0.3.x の gss-db が作った隠しシートを、今の形に直す（legacySheets.js）。
 * 2. 新しいスプレッドシートなら、定義の基準（baseline）の形のシートと初期値を作る（baseline.js）。
 * 3. 実行していない変更処理を順に実行する（upgrade.js）。失敗したら止まり、4 以降は行わない
 *    （見出しの名前を変える処理の前に列を足すと、新しい見出しの空の列ができてしまうため）。
 * 4. 目録・採番の記録・表のシートを作り、見出しの無い列を足す（区画は、書くときに作る。今ある区画には列を足す）。
 * 5. 採番の記録を今ある行に合わせ、索引を全部の行から作り直す。
 * 6. キャッシュを消す（途中で失敗したときも。シートの形が変わっているかもしれないため）。
 *
 * 索引の作り直しは、人がシートの行を直接直したあとの修復で、5 だけを行う。
 */

/**
 * スプレッドシートを、定義の今の形にする（新しいスプレッドシートの用意・シートの形とデータの変更・列の追加・索引の作り直し）
 * @param {GssdbDef} def
 * @param {{ spreadsheet?: GoogleAppsScript.Spreadsheet.Spreadsheet }} [options] spreadsheet: 省くと既定のスプレッドシート
 * @return {string[]} 結果（実行ログにも出す。使う側は、これに自分の準備の結果を続けてよい）
 */
function gssdbPrepareDb_(def, options = {}) {
  if ("defaults" in options) {
    throw new Error("gssdbPrepareDb_ に defaults は渡せません。初期値は、定義の baseline.defaults に書いてください。");
  }
  const ss = options.spreadsheet || gssdbCurrentSpreadsheet_();
  const tables = gssdbOpen_(def, ss);   // 定義の間違いは、シートを変える前に Error にする
  const results = gssdbWithScriptLock_(() => {
    try {
      // 0.3.x の名前の目録・記録のシートを見失うと、新しいスプレッドシートと取り違えるので、ほかの何よりも先に直す
      const legacy = gssdb_migrateLegacySheets_(def, ss);
      const fresh = !gssdb_isExistingSpreadsheet_(def, ss);
      if (!fresh) gssdb_assertBaselineReached_(def, ss);
      const first = fresh ? gssdb_createBaseline_(def, ss) : [gssdb_ensureUpgradeSheet_(def, ss)];
      const rest = [...gssdb_applyUpgrades_(def, ss), ...gssdb_ensureSheets_(def, ss, tables), ...gssdb_rebuildAll_(def, ss, tables)];
      // 新しいスプレッドシートでは、基準で作ったばかりのシートの「作成済み」は出さない
      return [...legacy, ...first, ...(fresh ? rest.filter((line) => !/: 作成済み$/.test(line) && !first.includes(line)) : rest)];
    } finally {
      gssdbClearCache_(tables);
    }
  }, 30000);
  Logger.log(results.join("\n"));
  return results;
}

/**
 * 索引を全部の行から作り直し、採番の記録を今ある行に合わせる。人がシートの行を消した・並べ替えた・足した・索引の列のセルを直したあとに実行する。
 * シート・列は足さない。実行していない変更処理がある・シートや列が無いときは、何もせずに GssdbError（DB の準備を案内する）
 * @param {GssdbDef} def
 * @param {{ spreadsheet?: GoogleAppsScript.Spreadsheet.Spreadsheet }} [options] spreadsheet: 省くと既定のスプレッドシート
 * @return {string[]} 結果（実行ログにも出す）
 */
function gssdbRebuildIndexes_(def, { spreadsheet } = {}) {
  const ss = spreadsheet || gssdbCurrentSpreadsheet_();
  const tables = gssdbOpen_(def, ss);
  const results = gssdbWithScriptLock_(() => {
    if (!gssdb_isExistingSpreadsheet_(def, ss)) {
      throw new GssdbError(`DB の準備がまだ終わっていません。${gssdb_prepareHint_(def)}`);
    }
    gssdb_assertBaselineReached_(def, ss);
    const pending = gssdbPendingUpgrades_(def, ss);
    if (pending.length) {
      throw new GssdbError(`DB の更新が済んでいません（${pending.map((u) => u.id).join("、")}）。${gssdb_prepareHint_(def)}`);
    }
    gssdb_reloadCatalog_(tables);
    gssdb_assertRebuildable_(tables);
    const lines = gssdb_rebuildAll_(def, ss, tables);
    return lines.length ? lines : ["索引のある表・連番の表はありません"];
  }, 30000);
  Logger.log(results.join("\n"));
  return results;
}

/**
 * シートや列が足りないときの案内の文
 * @param {GssdbDef} def
 * @return {string}
 */
function gssdb_prepareHint_(def) {
  return `DB の準備（${(def.adminFunctions && def.adminFunctions.prepareDb) || "gssdbPrepareDb_"}）を実行してください。`;
}

/**
 * 索引・採番の記録が今のシートと合わないときの案内の文
 * @param {GssdbDef} def
 * @return {string}
 */
function gssdb_rebuildHint_(def) {
  return `索引の作り直し（${(def.adminFunctions && def.adminFunctions.rebuildIndexes) || "gssdbRebuildIndexes_"}）を実行してください。`;
}

/**
 * 目録・採番の記録・表のシートを用意する（無ければ作り、見出しの無い列を足す。区画の表は、目録にある全部の区画）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {GssdbTables} tables
 * @return {string[]} 結果の行
 */
function gssdb_ensureSheets_(def, ss, tables) {
  const results = [];
  if (gssdb_hasPartitions_(def)) {
    const created = gssdb_ensureCatalogSheet_(def, ss);
    results.push(`${gssdb_catalogSheetName_(def)}: ${created ? "作成" : "作成済み"}`);
  }
  if (gssdb_hasSequences_(def)) {
    const created = gssdb_ensureSequenceSheet_(def, ss);
    results.push(`${gssdb_sequenceSheetName_(def)}: ${created ? "作成" : "作成済み"}`);
  }
  gssdb_reloadCatalog_(tables);
  for (const table of Object.values(tables)) {
    const leaves = gssdb_leafTables_([table]);
    results.push(...leaves.map((leaf) => gssdb_ensureLine_(leaf.def.sheetName, leaf.ensureSheet_())));
    if (!leaves.length) results.push(`${table.def.sheetName}: 区画はまだありません（書くときに作ります）`);
  }
  return results;
}

/**
 * シートを用意した結果の 1 行
 * @param {string} sheetName
 * @param {{ created: boolean, addedColumns: string[] }} result ensureSheet_ の結果
 * @return {string}
 */
function gssdb_ensureLine_(sheetName, { created, addedColumns }) {
  return `${sheetName}: ${created ? "作成" : "作成済み"}`
    + (addedColumns.length && !created ? `（列を追加: ${addedColumns.join("、")}）` : "");
}

/**
 * gss-db の隠しシートを用意する（目録・採番の記録）。あれば何もしない。SpreadsheetApp で書く
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name
 * @param {ReadonlyArray<string>} headers
 * @param {{ [header: string]: string }} [formats] 見出し → 列の表示形式
 * @return {boolean} 作ったか
 */
function gssdb_ensureHiddenSheet_(ss, name, headers, formats = {}) {
  const existing = ss.getSheetByName(name);
  if (existing && existing.getLastColumn() > 0) {
    return false;
  }
  const sheet = existing || ss.insertSheet(name);
  const dataRows = sheet.getMaxRows() - 1;
  for (const [header, format] of Object.entries(formats)) {
    if (dataRows > 0) sheet.getRange(2, headers.indexOf(header) + 1, dataRows, 1).setNumberFormat(format);
  }
  sheet.setFrozenRows(1);
  sheet.hideSheet();
  // 見出しは最後に書く。途中で止まっても、見出しの無いシートとして、次の実行で続きから用意できるように
  sheet.getRange(1, 1, 1, headers.length).setValues([[...headers]]);
  SpreadsheetApp.flush();   // このあと Sheets API で読むので、書いた見出しを反映しておく
  return true;
}

/**
 * 目録をシートから読み直す（区画の表が無ければ何もしない）。目録は、開いた表のすべてで共有する
 * @param {GssdbTables} tables
 */
function gssdb_reloadCatalog_(tables) {
  const partitioned = Object.values(tables).find((t) => t instanceof GssdbPartitionedTable);
  if (partitioned instanceof GssdbPartitionedTable) gssdb_loadCatalog_(partitioned.catalog_, { noCache: true });
}

/**
 * 索引と採番の記録を作り直せるか（要るシート・列がすべてあるか）を、書く前に確かめる。無ければ GssdbError（DB の準備を案内する）
 * @param {GssdbTables} tables
 */
function gssdb_assertRebuildable_(tables) {
  const targets = Object.values(tables).filter((t) => t.indexes_.length || t.sequence_);
  for (const table of targets) {
    if (table.sequence_) table.sequence_.sheet_();
    // 区画がまだ無くても、本体のスプレッドシートには索引のシートがあるはず
    if (table.indexes_.length) (table instanceof GssdbPartitionedTable ? table.template_ : table).indexSheet_();
  }
  const leaves = gssdb_leafTables_(targets);
  leaves.filter((leaf) => leaf.indexes_.length).forEach((leaf) => leaf.indexSheet_());
  gssdb_loadHeaders_(leaves);
}

/**
 * 採番の記録を今ある行に合わせ、索引を全部の行から作り直す（スクリプトのロックの中で、目録を読み直したあとに呼ぶ）。
 * 作り直す途中で止まっても、読むときは全部を読むので、結果は正しい（遅いだけ。もう一度実行すれば直る）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss 本体のスプレッドシート
 * @param {GssdbTables} tables
 * @return {string[]} 結果の行
 */
function gssdb_rebuildAll_(def, ss, tables) {
  const all = Object.values(tables);
  // 番号でない ID があると失敗するので、索引を空にする前に行う
  const results = all.flatMap((t) => (t.sequence_ ? [t.sequence_.sync_(gssdb_leafTables_([t]))] : []));
  if (!gssdb_hasIndexes_(def)) return results;
  const indexed = gssdb_leafTables_(all).filter((leaf) => leaf.indexes_.length);
  const name = gssdb_indexSheetName_(def);
  results.push(`${name}: ${gssdb_resetIndexSheet_(def, ss) ? "作成" : "作成済み"}`);
  // 1 つの索引のシートに、いくつもの表の索引が入る。表ごとに空にすると、ほかの表の索引が消えるので、先に 1 回ずつ空にする
  const others = new Map(indexed.filter((leaf) => leaf.spreadsheetId_() !== ss.getId()).map((leaf) => [leaf.spreadsheetId_(), leaf.spreadsheet_]));
  for (const other of others.values()) {
    if (gssdb_resetIndexSheet_(def, other)) results.push(`${name}: 作成（スプレッドシート「${other.getName()}」）`);
  }
  results.push(...indexed.map((leaf) => leaf.rebuildIndex_()));
  return results;
}

/**
 * 今あるスプレッドシートか（でなければ新しいスプレッドシート）。変更の記録のシートか、定義の最初の表のシートがあれば、今あるもの。
 * 記録のシートも見るのは、最初の表のシート名を変える変更（ctx.renameTable）を実行する前に、新しいものと取り違えないため。
 * 最初の表が区画の表なら、目録のシートか、sheetName のシート（区画に移す前の 1 つのシート）があれば、今あるスプレッドシートとする。
 * 基準を作っている途中のシートがあれば、表のシートがあっても、まだ新しいスプレッドシート（baseline.js）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {boolean}
 */
function gssdb_isExistingSpreadsheet_(def, ss) {
  if (ss.getSheetByName(gssdb_upgradeSheetName_(def))) return true;
  if (ss.getSheetByName(gssdb_draftSheetName_(def))) return false;
  const first = gssdb_firstTableDef_(def);
  if (ss.getSheetByName(first.sheetName)) return true;
  return !!first.partition && !!ss.getSheetByName(gssdb_catalogSheetName_(def));
}
