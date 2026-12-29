/**
 * 備品のリポジトリ。画面から呼ぶ関数（api.js）は、ここだけを使う。
 *
 * - gss-db を使うのはリポジトリだけ。シート名・行番号・gss-db の API を、ここから外に出さない
 *   （RDB に載せ替えるときは、リポジトリの中身だけを替える）。
 * - 画面とは DTO で受け渡す（toItemDto_）。中では、エンティティ（gss-db のレコード）のまま計算する。
 * - 1 つの関数の中で「読む表を決めて 1 回で読む → 確かめる → 1 回で書く」。書き込みはロックの中で行う。
 */

/**
 * @typedef {{
 *   id: string, version: number, row: number | null, partition: string | null,
 *   name: string, category: string, holder: string | null, dueDate: string | null, overdue: boolean, note: string | null,
 * }} ItemDto 画面に返す備品。version は次の保存の expectedVersion、row・partition は次の保存の rowHint・partitionHint
 *   （場所の手がかり。画面で計算に使わない。partition は区画の表のときだけ入る。区画を入れてもコードを変えずに済むよう、今から受け渡す）
 * @typedef {{ name: string, category: string, note?: string | null }} NewItemInput 備品の追加
 * @typedef {{ id: string, version: number, row?: number | null, partition?: string | null, name: string, note?: string | null }} ItemEditInput 備品の編集
 * @typedef {{ id: string, version: number, borrower: string, dueDate: string }} LendInput 貸し出し（dueDate は "yyyy-MM-dd"）
 * @typedef {{ id: string, version: number }} ReturnInput 返却
 * @typedef {{ ok: true, item: ItemDto } | { ok: false, conflict: true, item: ItemDto, message: string }} ItemSaveResult
 *   conflict: ほかの人が先に変えた（item は最新の内容）
 */

/**
 * 備品の一覧
 * @return {ItemDto[]}
 */
function listItems_() {
  const t = gssdbOpen_(LOAN_APP_DB);
  // 1 回で読む（区分はキャッシュにあればキャッシュから。そのときは備品だけを読む）
  gssdbLoad_([t.ITEM, t.CATEGORY]);
  const today = new Date();
  const items = t.ITEM.readAll().map(asItem_);
  const categories = t.CATEGORY.readAll().map(asCategory_);
  return sortItems_(items, categories).map((item) => toItemDto_(item, today));
}

/**
 * 使用中の区分（画面の選択肢）
 * @return {string[]}
 */
function listCategoryNames_() {
  const t = gssdbOpen_(LOAN_APP_DB);
  return t.CATEGORY.readAll().map(asCategory_)
    .filter((c) => c.active)
    .sort((a, b) => (a.sortOrder ?? Number.MAX_SAFE_INTEGER) - (b.sortOrder ?? Number.MAX_SAFE_INTEGER))
    .map((c) => c.name);
}

/**
 * 備品を追加する
 * @param {NewItemInput} input
 * @param {string} user
 * @return {ItemDto}
 */
function addItem_(input, user) {
  const name = requireText_(input.name, "備品名");
  return gssdbWithScriptLock_(() => {
    const t = gssdbOpen_(LOAN_APP_DB);
    // 区分と、備品の見出しだけを 1 回で読む（追加するだけなので、備品の行は要らない。列の位置は見出しで分かる）
    gssdbLoad_([t.CATEGORY], { headersOf: [t.ITEM] });
    assertActiveCategory_(t, input.category);
    const [record] = t.ITEM.insertMany([{ name, category: input.category, holder: null, dueDate: null, note: input.note || null }], user);
    return toItemDto_(asItem_(record), new Date());
  });
}

/**
 * 備品名・備考を変える（版を比べる）
 * @param {ItemEditInput} input
 * @param {string} user
 * @return {ItemSaveResult}
 */
function saveItem_(input, user) {
  const name = requireText_(input.name, "備品名");
  return gssdbWithScriptLock_(() => {
    const t = gssdbOpen_(LOAN_APP_DB);
    // 画面が覚えている行番号（row）が合っていれば、読み込み 1 回・書き込み 1 回で済む
    const result = t.ITEM.update(input.id, { name, note: input.note || null }, {
      expectedVersion: input.version, rowHint: input.row, partitionHint: input.partition, user,
    });
    const item = toItemDto_(asItem_(result.record), new Date());
    return result.ok ? { ok: true, item } : conflictResult_(item);
  });
}

/**
 * 貸し出す（備品の更新と、貸し出し記録の追加を、全部書くか何も書かないかで書く）
 * @param {LendInput} input
 * @param {string} user
 * @return {ItemSaveResult}
 */
function lendItem_(input, user) {
  const borrower = String(input.borrower ?? "").trim();
  const dueDate = fromDateText_(input.dueDate);
  return gssdbWithScriptLock_(() => {
    const t = gssdbOpen_(LOAN_APP_DB);
    // gssdbWriteBatch_ は、この実行の中で（ロックの中で）読んだ内容で版を比べるので、書く表を先に読んでおく
    gssdbLoad_([t.ITEM, t.LOAN]);
    const item = findItem_(t, input.id);
    const now = new Date();
    if (item.version !== input.version) return conflictResult_(toItemDto_(item, now));
    const refusal = lendRefusal_(item, { borrower, dueDate }, now);
    if (refusal) throw new GssdbError(refusal);
    const result = gssdbWriteBatch_([
      { table: t.ITEM, updates: [{ id: item.id, expectedVersion: item.version, changes: { holder: borrower, dueDate } }] },
      { table: t.LOAN, inserts: [{ id: gssdbNewId_(), itemId: item.id, borrower, lentAt: now, dueDate, returnedAt: null }] },
    ], user, { now });
    return batchResult_(result, now);
  });
}

/**
 * 返却を受け付ける（備品の更新と、貸し出し記録の更新を、全部書くか何も書かないかで書く）
 * @param {ReturnInput} input
 * @param {string} user
 * @return {ItemSaveResult}
 */
function returnItem_(input, user) {
  return gssdbWithScriptLock_(() => {
    const t = gssdbOpen_(LOAN_APP_DB);
    // 貸し出し記録は増え続ける。件数が多くなったら、備品に今の貸し出しの ID を持たせるなど、読む量を減らす形にする
    gssdbLoad_([t.ITEM, t.LOAN]);
    const item = findItem_(t, input.id);
    const now = new Date();
    if (item.version !== input.version) return conflictResult_(toItemDto_(item, now));
    const openLoan = t.LOAN.readAll().map(asLoan_).find((l) => l.itemId === item.id && l.returnedAt === null) || null;
    const refusal = returnRefusal_(item, openLoan);
    if (refusal) throw new GssdbError(refusal);
    const result = gssdbWriteBatch_([
      { table: t.ITEM, updates: [{ id: item.id, expectedVersion: item.version, changes: { holder: null, dueDate: null } }] },
      { table: t.LOAN, updates: [{ id: openLoan.id, expectedVersion: openLoan.version, changes: { returnedAt: now } }] },
    ], user, { now });
    return batchResult_(result, now);
  });
}

// ---------- ここから下は、このリポジトリの中だけで使う ----------

/**
 * エンティティ → 画面に返す DTO（Date は文字列にし、画面に要らない項目は入れない）
 * @param {ItemEntity} item
 * @param {Date} today
 * @return {ItemDto}
 */
function toItemDto_(item, today) {
  return {
    id: item.id,
    version: item.version,
    row: item._row ?? null,
    partition: item._partition ?? null,
    name: item.name,
    category: item.category,
    holder: item.holder,
    dueDate: toDateText_(item.dueDate),
    overdue: isOverdue_(item, today),
    note: item.note,
  };
}

/**
 * @param {ItemDto} latest
 * @return {ItemSaveResult}
 */
function conflictResult_(latest) {
  return { ok: false, conflict: true, item: latest, message: "ほかの人が先に変えました。最新の内容を表示します。" };
}

/**
 * gssdbWriteBatch_ の結果 → 画面に返す結果（最初の part が備品の更新）
 * @param {ReturnType<typeof gssdbWriteBatch_>} result
 * @param {Date} now
 * @return {ItemSaveResult}
 */
function batchResult_(result, now) {
  // ok での絞り込みは strict なしの型のチェックでは効かないので、in で絞り込む
  if ("conflict" in result) return conflictResult_(toItemDto_(asItem_(result.record), now));
  return { ok: true, item: toItemDto_(asItem_(result.updated[0][0]), now) };
}

/**
 * @param {GssdbTables} t
 * @param {string} id
 * @return {ItemEntity}
 */
function findItem_(t, id) {
  const record = t.ITEM.get(id);
  if (!record) throw new GssdbError("備品が見つかりません（削除されたかもしれません）。再読み込みしてください。");
  return asItem_(record);
}

/**
 * 使用中の区分でなければ GssdbError
 * @param {GssdbTables} t
 * @param {string} name
 */
function assertActiveCategory_(t, name) {
  const found = () => t.CATEGORY.readAll().map(asCategory_).some((c) => c.active && c.name === name);
  // キャッシュが古いかもしれない（管理者がシートに区分を足した直後など）ので、見つからなければシートから読み直して確かめる
  if (found() || (t.CATEGORY.reloadIfCached() && found())) return;
  throw new GssdbError(`区分「${name}」はありません。`);
}

/**
 * 空白を除いた文字列。空なら GssdbError
 * @param {any} value
 * @param {string} label
 * @return {string}
 */
function requireText_(value, label) {
  const text = String(value ?? "").trim();
  if (!text) throw new GssdbError(`${label}を入れてください。`);
  return text;
}

/**
 * レコードに型を付ける（値は変えない）
 * @param {GssdbRecord} record
 * @return {ItemEntity}
 */
function asItem_(record) {
  return /** @type {ItemEntity} */ (record);
}

/**
 * @param {GssdbRecord} record
 * @return {LoanEntity}
 */
function asLoan_(record) {
  return /** @type {LoanEntity} */ (record);
}

/**
 * @param {GssdbRecord} record
 * @return {CategoryEntity}
 */
function asCategory_(record) {
  return /** @type {CategoryEntity} */ (record);
}
