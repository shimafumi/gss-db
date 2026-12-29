/**
 * 行の ID（UUIDv7。先頭の 48 ビットが作った時刻）。
 * 新しい行の ID が索引の近いところに集まり、まとめて索引に入れるときに読み書きするページが減る（ADR 0023）。
 * GAS に UUIDv7 を作る関数は無いので、UUIDv4 の先頭と版の数字を置き換える（残りは v4 の乱数とバリアントのまま）
 * @return {string}
 */
function gssdbNewId_() {
  const time = Date.now().toString(16).padStart(12, "0");
  return `${time.slice(0, 8)}-${time.slice(8)}-7${Utilities.getUuid().slice(15)}`;
}

/**
 * 0 以上の数値 → 区画のキー（size ごとにまとめ、桁をそろえた文字列）。
 * キーは文字の順で比べるので、桁をそろえないと "10" が "9" より前になってしまう
 * @param {number} value
 * @param {number} [size] 1 つのキーにまとめる幅（例: 1000 なら 0〜999・1000〜1999…）
 * @return {string}
 */
function gssdbNumberKey_(value, size = 1) {
  if (!Number.isFinite(value) || value < 0 || !(size > 0)) {
    throw new Error(`gssdbNumberKey_: 0 以上の数値と、0 より大きい幅を渡してください（値: ${value}、幅: ${size}）。`);
  }
  return String(Math.floor(value / size)).padStart(16, "0");
}

/**
 * 数値の ID として正しいか（正の整数）
 * @param {any} id
 * @return {boolean}
 */
function gssdb_isNumericId_(id) {
  return Number.isSafeInteger(id) && id > 0;
}

/**
 * ID が渡されているか（"" は、無いものとする）
 * @param {any} id
 * @return {boolean}
 */
function gssdb_hasId_(id) {
  return id !== undefined && id !== null && id !== "";
}

/**
 * 足す行に、定義の付け方で ID を付ける（連番のほか。連番は GssdbSequence.assign_ が付ける）。
 * 数値の ID は、文字列だと索引・並びが崩れるので、正の整数でなければ Error
 * @param {GssdbTable} table
 * @param {{ [key: string]: any }[]} records
 * @return {{ [key: string]: any }[]}
 */
function gssdb_fillIds_(table, records) {
  if (!table.def.versioned) return records;
  const generate = gssdb_idGeneratorOf_(table.def);
  const numeric = table.idColumn_.base === "number";
  return records.map((r) => {
    if (!gssdb_hasId_(r.id)) {
      if (generate !== "uuid") {
        throw new Error(`表「${table.def.sheetName}」: 足す行には ID が要ります（system.id.generate が ${generate}）。`);
      }
      return { ...r, id: gssdbNewId_() };
    }
    if (numeric) gssdb_assertNumericId_(table.def.sheetName, r.id);
    return r;
  });
}

/**
 * @param {string} sheetName
 * @param {any} id
 */
function gssdb_assertNumericId_(sheetName, id) {
  if (!gssdb_isNumericId_(id)) {
    throw new Error(`表「${sheetName}」: ID「${id}」は正の整数（数値）にしてください。`);
  }
}
