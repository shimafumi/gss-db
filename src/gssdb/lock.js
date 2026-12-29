/** スクリプトのロックの中に入っている深さ（この実行の中。0 ならロックを持っていない） */
const gssdb_lockDepth_ = { script: 0 };

/**
 * 書き込みの排他。スクリプトのロックは、実行しているユーザーが違っても共有されるので、Web アプリからの書き込みがすべて順番になる
 * （シートを直接編集したものには効かない）。ロックが取れないときは GssdbError（少し待ってやり直してもらう）。
 * 同じ実行の中で入れ子に呼んだら、取り直さずにそのまま fn を呼ぶ（timeoutMs は使わない）。
 * @template T
 * @param {() => T} fn
 * @param {number} [timeoutMs]
 * @return {T}
 */
function gssdbWithScriptLock_(fn, timeoutMs = 10000) {
  // フレームワークの中（区画を作るときなど）でもスクリプトのロックを取るので、使う側がすでに取っていたら、そのロックの中で続ける。
  // 内側で取り直して releaseLock すると、外側の fn がまだ続いているのにロックを手放してしまうため
  const owner = gssdb_lockDepth_.script === 0;
  const lock = owner ? LockService.getScriptLock() : null;
  if (lock && !lock.tryLock(timeoutMs)) {
    throw new GssdbError("ほかの人の保存が続いています。少し待ってからやり直してください。");
  }
  gssdb_lockDepth_.script++;
  try {
    return fn();
  } finally {
    gssdb_lockDepth_.script--;
    if (lock) lock.releaseLock();
  }
}

/**
 * 本人の書き込みの排他（同じ人の 2 つのタブ・API を順番にする）。ほかの人の書き込みは待たせない。
 * 本人の行だけを書き、行を消さない表に使う（ほかの人の行と同じ行に書くことが無いので、全員共通のロックが要らない）。
 * 連番の表に足すところだけは、フレームワークが全員共通のロックも取る（番号を重複させないため。sequence.js）。
 * @template T
 * @param {() => T} fn
 * @param {number} [timeoutMs]
 * @return {T}
 */
function gssdbWithUserLock_(fn, timeoutMs = 10000) {
  const lock = LockService.getUserLock();
  if (!lock.tryLock(timeoutMs)) {
    throw new GssdbError("別のタブの保存が続いています。少し待ってからやり直してください。");
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}
