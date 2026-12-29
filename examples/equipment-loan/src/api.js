/**
 * 画面（google.script.run）と、管理者（GAS エディタ・メニュー）から呼ぶ関数。
 *
 * - 名前の末尾に _ を付けない（末尾が _ の関数は google.script.run から呼べない）。ほかの関数はすべて末尾を _ にする。
 * - リポジトリだけを使い、gss-db を直接使わない。
 * - 例外は画面に投げず、{ ok: false, message } にして返す。GssdbError は利用者に見せてよいメッセージ、
 *   ほかの例外はログに残して一般的なメッセージにする。
 */

/**
 * 画面を開いたときに要るもの
 * @return {{ ok: true, items: ItemDto[], categories: string[] } | { ok: false, message: string }}
 */
function loadScreen() {
  return respond_(() => ({ ok: true, items: listItems_(), categories: listCategoryNames_() }));
}

/**
 * @param {NewItemInput} input
 */
function addItem(input) {
  return respond_(() => ({ ok: true, item: addItem_(input, currentUser_()) }));
}

/**
 * @param {ItemEditInput} input
 */
function saveItem(input) {
  return respond_(() => saveItem_(input, currentUser_()));
}

/**
 * @param {LendInput} input
 */
function lendItem(input) {
  return respond_(() => lendItem_(input, currentUser_()));
}

/**
 * @param {ReturnInput} input
 */
function returnItem(input) {
  return respond_(() => returnItem_(input, currentUser_()));
}

/** 管理者: DB の準備（新しいスプレッドシートのときと、push のあとに実行する。何度実行してもよい） */
function prepareDb() {
  return gssdbPrepareDb_(LOAN_APP_DB);
}

/** 管理者: シートの行を直接直したあとに、索引を作り直す */
function rebuildIndexes() {
  return gssdbRebuildIndexes_(LOAN_APP_DB);
}

/** 管理者: マスタのシートを直接直したあとに、キャッシュを消す */
function clearMasterCache() {
  gssdbClearCache_(gssdbOpen_(LOAN_APP_DB));
}

/**
 * 例外を、画面に返す結果にする
 * @template T
 * @param {() => T} fn
 * @return {T | { ok: false, message: string }}
 */
function respond_(fn) {
  try {
    return fn();
  } catch (e) {
    if (e instanceof GssdbError) return { ok: false, message: e.message };
    console.error(e);
    return { ok: false, message: "処理できませんでした。時間をおいてもう一度試し、続くときは管理者に連絡してください。" };
  }
}

/** 変更した人（作成者・最終更新者に入れる） */
function currentUser_() {
  return Session.getActiveUser().getEmail();
}
