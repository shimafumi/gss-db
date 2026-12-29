/**
 * エンティティと業務のルール。
 *
 * エンティティは gss-db のレコード（ただのオブジェクト）に型を付けたもの。クラスにしない
 * （gss-db はレコードをコピーして返すので、メソッドは残らない）。
 * ルールは、エンティティを受け取って結果を返す関数にする。シート・gss-db・画面には頼らない
 * （RDB に載せ替えても、このファイルは変えずに済む）。
 */

/**
 * @typedef {{
 *   id: string, version: number, _row?: number, _partition?: string,
 *   name: string, category: string, holder: string | null, dueDate: Date | null, note: string | null,
 *   createdAt: Date, createdBy: string, updatedAt: Date, updatedBy: string,
 * }} ItemEntity 備品
 * @typedef {{
 *   id: string, version: number, _row?: number, _partition?: string,
 *   itemId: string, borrower: string, lentAt: Date, dueDate: Date, returnedAt: Date | null,
 *   createdAt: Date, createdBy: string, updatedAt: Date, updatedBy: string,
 * }} LoanEntity 貸し出し記録
 * @typedef {{ name: string, active: boolean, sortOrder: number | null, _row?: number }} CategoryEntity 区分（マスタ）
 */

/**
 * その日の 0 時
 * @param {Date} date
 * @return {Date}
 */
function startOfDay_(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

/**
 * 返却予定日を過ぎているか
 * @param {ItemEntity} item
 * @param {Date} today
 * @return {boolean}
 */
function isOverdue_(item, today) {
  return item.holder !== null && item.dueDate !== null && item.dueDate < startOfDay_(today);
}

/**
 * 貸し出せない理由（貸し出せるなら null）
 * @param {ItemEntity} item
 * @param {{ borrower: string, dueDate: Date | null }} request
 * @param {Date} today
 * @return {string | null}
 */
function lendRefusal_(item, request, today) {
  if (item.holder !== null) return `「${item.name}」は貸し出し中です（${item.holder}）。`;
  if (!request.borrower) return "借りる人を入れてください。";
  if (!request.dueDate) return "返却予定日を入れてください。";
  if (request.dueDate < startOfDay_(today)) return "返却予定日が過ぎています。";
  return null;
}

/**
 * 返却を受け付けられない理由（受け付けられるなら null）
 * @param {ItemEntity} item
 * @param {LoanEntity | null} openLoan まだ返却されていない貸し出し記録
 * @return {string | null}
 */
function returnRefusal_(item, openLoan) {
  if (item.holder === null) return `「${item.name}」は貸し出していません。`;
  if (!openLoan) return `「${item.name}」の貸し出し記録が見つかりません。`;
  return null;
}

/**
 * 一覧の並び（区分の並び順 → 備品名）
 * @param {ItemEntity[]} items
 * @param {CategoryEntity[]} categories
 * @return {ItemEntity[]}
 */
function sortItems_(items, categories) {
  const orderOf = new Map(categories.map((c) => [c.name, c.sortOrder ?? Number.MAX_SAFE_INTEGER]));
  const order = (/** @type {ItemEntity} */ item) => orderOf.get(item.category) ?? Number.MAX_SAFE_INTEGER;
  return [...items].sort((a, b) => order(a) - order(b) || a.name.localeCompare(b.name));
}
