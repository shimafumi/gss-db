/**
 * Sheets API（高度なサービス Sheets）の呼び出しの部品。表の読み書きは、すべて Sheets API で行う。
 *
 * - SpreadsheetApp は、呼び出しのたびの待ちと、書き込みの反映（flush）の待ちが大きい。Sheets API は 1 回のリクエストで
 *   複数のシートを読め、書き込みは応答が返った時点で終わっている。
 * - 読むときは、値をそのまま（UNFORMATTED_VALUE）、日付は通し番号（SERIAL_NUMBER）で受け取り、日付に戻す（gssdbSerialToDate_）。
 * - 書くときは RAW（文字列を数式や数値として解釈させない）で、日付は通し番号にして送る（gssdbDateToSerial_）。
 *   通し番号は表示形式が無いと数字に見えるので、日付の列には DB の準備で表示形式を付ける。
 * - SpreadsheetApp で書いた内容は、flush するまで Sheets API から見えない。SpreadsheetApp で書くところは、最後に flush する。
 * - 通し番号は、スプレッドシートのタイムゾーンでの日時として扱う。appsscript.json の timeZone と、スプレッドシートの
 *   タイムゾーンを同じにしておく。
 */

/**
 * ranges（A1 表記）の値を 1 回のリクエストで読む。範囲ごとの 2 次元配列を返す（日付は通し番号）。
 * 表でないシート（ほかのスプレッドシートの決まった形のシートなど）にも使う。
 * Sheets API は、行の末尾の空のセルと、末尾の空の行を返さない（呼び出し側で空として扱う）。
 * @param {string} spreadsheetId
 * @param {string[]} ranges
 * @return {any[][][]}
 */
function gssdbSheetsGet_(spreadsheetId, ranges) {
  return gssdb_batchGetValues_(spreadsheetId, ranges);
}

/**
 * 複数の範囲（A1 表記）に、1 回のリクエストで値を書く（RAW。文字を式・数値として読ませない）。"" はセルを空にする。
 * 表でないシートに使う（表は GssdbTable の書き込みを使う）。
 * @param {string} spreadsheetId
 * @param {{ range: string, values: any[][] }[]} data
 */
function gssdbSheetsUpdate_(spreadsheetId, data) {
  gssdb_waitForQuota_("write");
  const started = Date.now();
  try {
    Sheets.Spreadsheets.Values.batchUpdate({ valueInputOption: "RAW", data }, spreadsheetId);
  } finally {
    gssdb_addStats_({ writeMs: Date.now() - started, writes: 1 });
  }
}

/**
 * @param {string} spreadsheetId
 * @param {string[]} ranges
 * @return {any[][][]}
 */
function gssdb_batchGetValues_(spreadsheetId, ranges) {
  gssdb_waitForQuota_("read");
  const started = Date.now();
  let values = [];
  try {
    const response = Sheets.Spreadsheets.Values.batchGet(spreadsheetId, {
      ranges,
      valueRenderOption: "UNFORMATTED_VALUE",
      dateTimeRenderOption: "SERIAL_NUMBER",
    });
    values = ranges.map((_, i) => ((response.valueRanges || [])[i] || {}).values || []);
    return values;
  } finally {
    gssdb_addStats_({ readMs: Date.now() - started, reads: 1, rowsRead: values.reduce((n, v) => n + v.length, 0) });
  }
}

/**
 * 表の読み書きで Sheets API を呼ぶ。失敗したら、シートが無いせいなら DB の準備を案内する GssdbError、
 * それ以外は分かりやすいメッセージの Error にする。
 * 書いたら、その表の、一部だけを読んだ行（preload.js・readBy.js・indexRead.js）を捨てる（書く前の古い行を get・readBy が返さないように。失敗しても書けていることがある）。
 * @template T
 * @param {GssdbSheetSource[]} tables 呼び出しで使う表・採番の記録（シートがあるかを確かめる）
 * @param {() => T} fn
 * @param {"read"|"write"} [kind] 読み込みなら "read"（回数は gssdb_batchGetValues_ が数える）。既定は書き込み
 * @return {T}
 */
function gssdb_callSheetsApi_(tables, fn, kind = "write") {
  if (kind === "write") gssdb_waitForQuota_("write");
  const started = Date.now();
  try {
    return fn();
  } catch (e) {
    if (e instanceof GssdbError) {
      throw e;
    }
    tables.forEach((t) => t.sheet_());   // シートが無ければ、ここで DB の準備を案内する GssdbError になる
    throw new Error(`Sheets API の呼び出しに失敗しました（高度なサービス Sheets が有効か確かめてください）: ${e.message}`);
  } finally {
    // 読み込みの時間・回数は gssdb_batchGetValues_ が数える
    if (kind === "write") {
      gssdb_addStats_({ writeMs: Date.now() - started, writes: 1 });
      tables.forEach((t) => { if (t instanceof GssdbTable) t.forgetPartial_(); });
    }
  }
}

/**
 * シートの行数・列数より外の範囲を読もうとした失敗か（rowHint が古いときなど。読み方を変えてやり直せる）
 * @param {any} e
 * @return {boolean}
 */
function gssdb_isGridLimitError_(e) {
  return /exceeds grid limits/.test(String(e && e.message));
}

/**
 * シート名を A1 表記の範囲にする（' で囲み、中の ' は 2 つ重ねる）
 * @param {string} name
 * @return {string}
 */
function gssdbQuoteSheetName_(name) {
  return `'${String(name).replace(/'/g, "''")}'`;
}

/**
 * 列番号（1 始まり）→ 列の文字（1 → A、27 → AA）
 * @param {number} no
 * @return {string}
 */
function gssdbColumnLetter_(no) {
  let s = "";
  for (let n = no; n > 0; n = Math.floor((n - 1) / 26)) {
    s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  }
  return s;
}

/**
 * 通し番号（1899/12/30 を 0 とする日数。小数部は時刻）→ Date。
 * 通し番号はスプレッドシートのタイムゾーンでの日時なので、同じ年月日・時刻の Date をスクリプトのタイムゾーンで作る。
 * @param {number} serial
 * @return {Date}
 */
function gssdbSerialToDate_(serial) {
  const utc = new Date(Math.round((serial * 86400 + Date.UTC(1899, 11, 30) / 1000)) * 1000);
  return new Date(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate(), utc.getUTCHours(), utc.getUTCMinutes(), utc.getUTCSeconds());
}

/**
 * Date → 通し番号（gssdbSerialToDate_ の逆。秒まで）
 * @param {Date} date
 * @return {number}
 */
function gssdbDateToSerial_(date) {
  const utc = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate(), date.getHours(), date.getMinutes(), date.getSeconds());
  return (utc - Date.UTC(1899, 11, 30)) / 86400000;
}
