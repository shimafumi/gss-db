/**
 * 画面との日付の受け渡し（"yyyy-MM-dd" の文字列）。
 * google.script.run は Date を受け渡せないので、DTO では日付を文字列にする。
 * スクリプトのタイムゾーン（appsscript.json の timeZone）の日付として扱う。
 */

/**
 * @param {Date | null} date
 * @return {string | null}
 */
function toDateText_(date) {
  if (!date) return null;
  const pad = (/** @type {number} */ n) => String(n).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

/**
 * 空なら null。形が違う・無い日付なら GssdbError（利用者の入力の誤り）
 * @param {string | null | undefined} text
 * @return {Date | null}
 */
function fromDateText_(text) {
  if (text === null || text === undefined || text === "") return null;
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(text));
  const date = m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
  if (!date || toDateText_(date) !== text) {
    throw new GssdbError(`日付「${text}」が読めません（例: 2026-04-01）。`);
  }
  return date;
}
