/**
 * 列の型と、セルの値 ⇔ レコードの値の変換。
 *
 * 組み込みの型: id・text・url（文字列）、number、boolean、date・datetime（Date）。
 * 使う側の型は、定義の columnTypes に { like: 組み込みの型, fromCell } で足す（例: 期日は date と同じ、並び順は数値のセルを文字列にして読む）。
 * - like: セルへの書き方・日付の表示形式・空のときの値を、どの組み込みの型と同じにするか（省くと text）。
 * - fromCell: 空でないセルの値 → レコードの値（省くと like の型の読み方）。日付の型なら、通し番号を Date にしてから渡す。
 */

/** 日付の型と、DB の準備で付ける表示形式 */
const GSSDB_DATE_FORMATS = Object.freeze({
  date: "yyyy/mm/dd",
  datetime: "yyyy/mm/dd hh:mm:ss",
});

/** 組み込みの型 */
const GSSDB_BUILTIN_TYPES = Object.freeze(["id", "text", "url", "number", "boolean", "date", "datetime"]);

/** 範囲で読める（値を比べられる）組み込みの型（readRange） */
const GSSDB_RANGE_TYPES = Object.freeze(["id", "text", "url", "number", "date", "datetime"]);

/**
 * レコードの値を比べる（a が小さければ負、同じなら 0、大きければ正）。Date は時刻、数値は数、文字は文字の順。
 * 種類の違う値は比べられないので Error（日付の列に文字を渡したなど）
 * @param {any} a
 * @param {any} b
 * @return {number}
 */
function gssdb_compareValues_(a, b) {
  if (a instanceof Date && b instanceof Date) return a.getTime() - b.getTime();
  if (typeof a === "number" && typeof b === "number") return a - b;
  if (typeof a === "string" && typeof b === "string") return a < b ? -1 : a > b ? 1 : 0;
  throw new Error(`値を比べられません（${gssdb_kindOf_(a)} と ${gssdb_kindOf_(b)}）。列の値と同じ種類の値を渡してください。`);
}

/**
 * @param {any} value
 * @return {string}
 */
function gssdb_kindOf_(value) {
  return value instanceof Date ? "日時" : typeof value;
}

/**
 * 表の列（システムの列と使う側の列）に、組み込みの型（base）と読み方（fromCell）を付ける。知らない型は Error。
 * 順は、ID・使う側の列・版・削除の列（DB の準備で作るシートの列の順）
 * @param {GssdbDef} dbDef
 * @param {GssdbTableDef} tableDef
 * @return {GssdbColumn[]}
 */
function gssdb_resolveColumns_(dbDef, tableDef) {
  const types = dbDef.columnTypes || {};
  const system = gssdb_systemColumns_(tableDef);
  gssdb_assertUserColumns_(tableDef, system);
  const user = tableDef.columns.map((col) => {
    if (GSSDB_BUILTIN_TYPES.includes(col.type)) {
      return { ...col, base: col.type, fromCell: null };
    }
    const custom = types[col.type];
    if (!custom) {
      throw new Error(`表「${tableDef.sheetName}」の列「${col.name}」の型「${col.type}」がありません（columnTypes に足してください）。`);
    }
    const base = custom.like || "text";
    if (!GSSDB_BUILTIN_TYPES.includes(base)) {
      throw new Error(`型「${col.type}」の like「${base}」は組み込みの型ではありません（${GSSDB_BUILTIN_TYPES.join("・")}）。`);
    }
    return { ...col, base, fromCell: custom.fromCell || null };
  });
  const { id, ...rest } = system;
  return [...(id ? [id] : []), ...user, ...Object.values(rest)];
}

/**
 * セルの値（Sheets API で読んだ値。日付は通し番号）→ レコードの値（空は null。boolean は false）
 * @param {GssdbColumn} col
 * @param {any} value
 */
function gssdb_fromCell_(col, value) {
  if (GSSDB_DATE_FORMATS[col.base] && typeof value === "number") {
    value = gssdbSerialToDate_(value);
  }
  if (value === "" || value === null || value === undefined) {
    return col.base === "boolean" ? false : null;
  }
  if (col.fromCell) {
    return col.fromCell(value);
  }
  switch (col.base) {
    case "boolean":
      return value === true || /^true$/i.test(String(value));
    case "number":
      return typeof value === "number" ? value : (Number.isFinite(Number(value)) ? Number(value) : null);
    case "date":
    case "datetime":
      return value instanceof Date ? value : null;   // 日付でない値（TBD など）は空
    default:
      return String(value);
  }
}

/**
 * レコードの値 → Sheets API で書く値（null・undefined は空のセル、Date は通し番号）
 * @param {GssdbColumn} col
 * @param {any} value
 */
function gssdb_toCell_(col, value) {
  if (value === null || value === undefined) {
    return col.base === "boolean" ? false : "";
  }
  if (col.base === "boolean") {
    return !!value;
  }
  if (value instanceof Date) {
    return gssdbDateToSerial_(value);
  }
  return value;
}

/**
 * Sheets API で書く値（gssdb_toCell_ の結果）→ spreadsheets.batchUpdate の CellData（空は値なし）
 * @param {any} value
 */
function gssdb_toCellData_(value) {
  if (value === "" || value === null || value === undefined) return {};
  if (typeof value === "boolean") return { userEnteredValue: { boolValue: value } };
  if (typeof value === "number") return { userEnteredValue: { numberValue: value } };
  return { userEnteredValue: { stringValue: String(value) } };
}

/**
 * 見出しの照合用（前後の空白を除き、連続する空白・改行を 1 つの空白にする）
 * @param {any} text
 * @return {string}
 */
function gssdb_normalizeHeader_(text) {
  return String(text ?? "").replace(/\s+/g, " ").trim();
}

/**
 * 行の配列を width の長さにする（Sheets API が省いた末尾の空のセルを "" で埋める）
 * @param {any[]|undefined} row
 * @param {number} width
 * @return {any[]}
 */
function gssdb_padRow_(row, width) {
  const cells = row ? [...row] : [];
  while (cells.length < width) cells.push("");
  return cells;
}
