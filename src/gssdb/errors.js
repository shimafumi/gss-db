/**
 * 利用者に見せてよいエラー（入力・データの状態によるもの。例: DB の準備をしていない・ほかの人の保存が続いている）。
 * 使う側は、画面から呼ぶ関数で、これを利用者へのメッセージにする（ほかの例外はログに残して一般的なメッセージにする）。
 */
class GssdbError extends Error {
  /**
   * @param {string} message
   * @param {ErrorOptions} [options]
   */
  constructor(message, options) {
    super(message, options);
    this.name = "GssdbError";
  }
}
