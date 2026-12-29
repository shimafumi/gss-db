/**
 * 基準（定義の baseline）。新しいスプレッドシートを作り始める形（表と初期値）で、ここから upgrades を順に当てると、今の形になる（ADR 0025）。
 *
 * - 新しいスプレッドシートも、今あるスプレッドシートも、同じ変更処理を通る。初期値の追加・変更・削除も、変更処理に 1 回だけ書けばよい。
 * - upgrades が長くなったら、今の表と初期値を基準に写し、upgradeId を最後の処理の id にする（まとめる）。
 *   まとめた処理は upgrades に残しておいてよい（新しいスプレッドシートでは実行しない）。すべての環境で実行し終えたら消す。
 *   消したあとで、実行していないスプレッドシートに出会ったら、GssdbError にする（変更を飛ばしたまま使わせないため）。
 * - 作っている間は、変更の記録のシートを別の名前（末尾が _draft）にしておき、作り終えてから今の名前にする。
 *   途中で止まっても、別の名前のシートがあれば、続きから基準を作る。
 */

/**
 * 基準を作っている途中の、変更の記録のシートの名前
 * @param {GssdbDef} def
 * @return {string}
 */
function gssdb_draftSheetName_(def) {
  return `${gssdb_upgradeSheetName_(def)}_draft`;
}

/**
 * 新しいスプレッドシートに、基準の表と初期値を作り、基準に含む変更処理を実行済みとして記録する
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {string[]} 結果の行
 */
function gssdb_createBaseline_(def, ss) {
  const { upgradeId, tables, defaults = {} } = def.baseline || {};
  const upgrades = gssdb_upgradesOf_(def);
  const at = upgradeId ? upgrades.findIndex((u) => u.id === upgradeId) : -1;
  if (!tables && upgrades.length > at + 1) {
    throw new Error("定義の baseline.tables がありません。upgrades を足したら、その変更の前の表の形を baseline.tables に書いてください（新しいスプレッドシートは、そこから upgrades を順に当てて作ります）。");
  }
  const from = tables || def.tables;
  const unknown = Object.keys(defaults).filter((key) => !from[key]);
  if (unknown.length) throw new Error(`定義の baseline.defaults の表「${unknown.join("、")}」が、基準の表にありません。`);
  gssdbOpen_({ ...def, tables: from }, ss);   // 基準の定義の間違いは、シートを作る前に Error にする
  const draft = gssdb_draftSheetName_(def);
  const sheet = ss.getSheetByName(draft) || ss.insertSheet(draft);
  const lines = gssdb_createTables_(def, ss, from, defaults);
  const included = at >= 0 ? upgrades.slice(0, at + 1) : upgradeId ? [{ id: upgradeId, description: "（基準に含む）", run: () => {} }] : [];
  const name = gssdb_upgradeSheetName_(def);
  const values = [[...GSSDB_UPGRADE_HEADERS], ...gssdb_upgradeRows_(def, included)];
  sheet.clear();
  sheet.getRange(1, 1, values.length, GSSDB_UPGRADE_HEADERS.length).setValues(values);
  sheet.setFrozenRows(1);
  sheet.hideSheet();
  SpreadsheetApp.flush();
  sheet.setName(name);
  SpreadsheetApp.flush();
  return [`${name}: 作成${upgradeId ? `（「${upgradeId}」までの変更は基準に含む）` : ""}`, ...lines];
}

/**
 * 表のシートを用意し、空の表に初期値を書く（基準と ctx.createTable）。途中で止まっても、もう一度呼べば続きから作る
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {{ [key: string]: GssdbTableDef }} tableDefs
 * @param {{ [key: string]: { [key: string]: any }[] }} defaults
 * @return {string[]} 結果の行
 */
function gssdb_createTables_(def, ss, tableDefs, defaults) {
  // 表の形が今の定義と違うことがあるので、読んだ内容をキャッシュに残さない
  const own = { ...def, tables: tableDefs, cache: { ...def.cache, enabled: () => false } };
  const tables = gssdbOpen_(own, ss);
  const lines = gssdb_ensureSheets_(own, ss, tables);
  // 連番の表に足すには番号の記録が、索引のある表に足すには索引のシートが要る。索引の中身は、DB の準備の最後に作り直す
  Object.values(tables).forEach((t) => { if (t.sequence_) t.sequence_.sync_(gssdb_leafTables_([t])); });
  if (gssdb_hasIndexes_(own) && gssdb_ensureHiddenSheet_(ss, gssdb_indexSheetName_(own), GSSDB_INDEX_HEADERS)) {
    lines.push(`${gssdb_indexSheetName_(own)}: 作成`);
  }
  lines.push(...gssdb_writeDefaults_(tables, defaults));
  SpreadsheetApp.flush();   // このあとの変更処理が、書いた行を SpreadsheetApp で読むので反映しておく
  return lines;
}

/**
 * 空の表に初期値を書く。1 つの表の分は、全部書くか何も書かないか（一部だけ書いて止まると、次の実行で空の表に見えず、残りが書かれないため）
 * @param {GssdbTables} tables
 * @param {{ [key: string]: { [key: string]: any }[] }} defaults
 * @return {string[]} 結果の行
 */
function gssdb_writeDefaults_(tables, defaults) {
  const targets = Object.entries(tables).filter(([key]) => (defaults[key] || []).length);
  gssdbLoad_(targets.map(([, table]) => table), { noCache: true });
  return targets.filter(([, table]) => table.readAll().length === 0).map(([key, table]) => {
    const rows = defaults[key];
    if (table instanceof GssdbPartitionedTable) {
      gssdbWriteBatch_([{ table, inserts: rows }], "");   // insertMany は、区画ごとに分けて書く
    } else {
      table.insertMany(rows);
    }
    return `${table.def.sheetName}: 初期値を ${rows.length} 行書きました`;
  });
}

/**
 * 今あるスプレッドシートが、基準に含めた変更処理を実行し終えているか（まだなら、upgrades に残っていて、これから実行できるか）。
 * どちらでもなければ GssdbError（変更が抜けたままになるため）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function gssdb_assertBaselineReached_(def, ss) {
  const id = def.baseline && def.baseline.upgradeId;
  if (!id || gssdb_upgradesOf_(def).some((u) => u.id === id) || gssdb_appliedUpgradeIds_(def, ss).has(id)) return;
  throw new GssdbError(`このスプレッドシートは、基準に含めた DB の更新「${id}」をまだ実行していません。この更新が upgrades に残っている版で、先に ${gssdb_prepareHint_(def)}`);
}
