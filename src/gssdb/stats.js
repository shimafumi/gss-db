/**
 * 計測。fn の中の Sheets API の時間・回数と、読んだ値をレコードに変える時間を数える（gssdbWithStats_ の中だけ）。
 * 本物の GAS で、表の形（区画・索引など）や読み方ごとの速さを比べるために使う。ふだんは数えない。
 */

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ ms: number, waitMs: number, readMs: number, writeMs: number, convertMs: number, rowsRead: number, reads: number, writes: number }} GssdbStats
 *   ms: fn 全体の時間（回数の上限で待った時間を含む）。waitMs: そのうち、回数の上限で待った時間（gssdbWithQuotaWait_）。
 *   readMs・writeMs: Sheets API の読み込み・書き込みの時間（回数の上限で待った時間は入れない）。
 *   convertMs: 読んだ値をレコードに変える時間。rowsRead: Sheets API が返した行の数（見出しの行・列だけの範囲の行も数える）。
 *   reads・writes: Sheets API の読み込み・書き込みの回数。時間はミリ秒
 */

/** @type {{ current: GssdbStats|null }} 数えている途中の値（gssdbWithStats_ の外は null） */
const gssdb_stats_ = { current: null };

/**
 * fn を実行し、その中の Sheets API の時間・回数などを返す。入れ子に呼んでもよい（内側の値は外側にも足す）。
 * 終わったら（失敗しても）元に戻す
 * @template T
 * @param {() => T} fn
 * @return {{ result: T, stats: GssdbStats }}
 */
function gssdbWithStats_(fn) {
  const outer = gssdb_stats_.current;
  /** @type {GssdbStats} */
  const stats = { ms: 0, waitMs: 0, readMs: 0, writeMs: 0, convertMs: 0, rowsRead: 0, reads: 0, writes: 0 };
  gssdb_stats_.current = stats;
  const started = Date.now();
  try {
    const result = fn();
    stats.ms = Date.now() - started;
    return { result, stats: { ...stats } };
  } finally {
    gssdb_stats_.current = outer;
    if (outer) {
      const { ms, ...inner } = stats;
      gssdb_addStats_(inner);
    }
  }
}

/**
 * 数えている途中なら、値を足す（gssdbWithStats_ の外では何もしない）
 * @param {Partial<GssdbStats>} delta
 */
function gssdb_addStats_(delta) {
  const stats = gssdb_stats_.current;
  if (!stats) return;
  for (const [key, value] of Object.entries(delta)) {
    stats[key] += value;
  }
}
