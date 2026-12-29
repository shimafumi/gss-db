/**
 * Sheets API の 1 分あたりの回数の上限に当たらないよう、呼ぶ前に待つ（gssdbWithQuotaWait_ の中だけ）。
 *
 * - Sheets API には、ユーザーごと・1 分あたりの読み込み・書き込みの回数の上限がある（既定はどちらも 60 回）。
 *   本物の GAS での検証のように 1 人で短い時間に多く呼び続けると、上限を超えて、あとの呼び出しが失敗する。
 * - ふだんの Web アプリでは待たない（limit が 0。保存はロックの中なので、待つとほかの人の保存を待たせる）。
 */

/**
 * limit: 1 分あたりの回数（0 なら待たない）。calls: 直近の呼び出しの時刻（種類ごと）。waits: 待った回数・合計の時間
 * @type {{ windowMs: number, marginMs: number, limit: number, calls: { read: number[], write: number[] }, waits: { count: number, ms: number } }}
 */
const gssdb_quota_ = { windowMs: 60 * 1000, marginMs: 1000, limit: 0, calls: { read: [], write: [] }, waits: { count: 0, ms: 0 } };

/**
 * fn の間だけ、Sheets API の呼び出しを 1 分あたり limit 回までにする（超えそうなら待つ）。終わったら（失敗しても）元に戻す
 * @template T
 * @param {number} limit 1 分あたりの回数（読み込み・書き込みのそれぞれ）
 * @param {() => T} fn
 * @return {{ result: T, waits: { count: number, ms: number } }} waits: 待った回数と合計の時間（ミリ秒）
 */
function gssdbWithQuotaWait_(limit, fn) {
  const saved = { limit: gssdb_quota_.limit, calls: gssdb_quota_.calls, waits: gssdb_quota_.waits };
  gssdb_quota_.limit = limit;
  gssdb_quota_.calls = { read: [], write: [] };
  gssdb_quota_.waits = { count: 0, ms: 0 };
  try {
    const result = fn();
    return { result, waits: { ...gssdb_quota_.waits } };
  } finally {
    Object.assign(gssdb_quota_, saved);
  }
}

/**
 * Sheets API を呼ぶ前に呼ぶ。gssdbWithQuotaWait_ の中で、直近 1 分の同じ種類の呼び出しが limit 回に達していたら待つ
 * @param {"read"|"write"} kind
 */
function gssdb_waitForQuota_(kind) {
  if (!gssdb_quota_.limit) return;
  const calls = gssdb_quota_.calls[kind];
  const now = Date.now();
  while (calls.length && calls[0] <= now - gssdb_quota_.windowMs) calls.shift();
  if (calls.length >= gssdb_quota_.limit) {
    // marginMs は時計のずれの分
    const ms = calls[0] + gssdb_quota_.windowMs - now + gssdb_quota_.marginMs;
    Utilities.sleep(ms);
    gssdb_quota_.waits.count++;
    gssdb_quota_.waits.ms += ms;
    gssdb_addStats_({ waitMs: ms });
    calls.shift();
  }
  calls.push(Date.now());
}
