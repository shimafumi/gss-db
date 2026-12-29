/**
 * 索引のシート。索引のある表（定義に indexes がある表）の「列の値 → 行番号と ID」を、値の順に並べて持つ（ADR 0022）。
 * 読み方は indexRead.js、書き方は indexWrite.js。行番号は使う側に出さない。
 *
 * - データのシートと同じスプレッドシートの隠しシート（定義の indexSheetName。既定「_gssdb_index」）に置く（データと 1 回で書くため）。
 *   1 つのスプレッドシートの、索引のある表のすべてで共有する。
 * - 1 行が 1 ページ。from 以上・to 未満の値を受け持ち、[値, 行番号, ID] を値の順に並べた JSON（entries）を持つ。ページどうしはすき間なくつながる。
 *   from と to が同じページは、その値だけを受け持つ（同じ値が 1 ページに収まらないとき）。
 * - A〜D 列が、どのページを読むかの案内を兼ねる（別に持たないので、案内とページがずれない）。
 * - column が空の行は、データのシートごとに 1 つ。索引に載せた最後の行の行番号と ID を持つ。その下の行は、まだ索引に無いので、毎回読む。
 * - ページは動かさない。長くなったら分けて、後ろをシートの最後に足す（案内をキャッシュに置けるように）。
 * - どの索引のある表にも、ID の索引を足す（ID だけで行を探すとき（get など）に、全体を読まないため）。
 */

/** 索引のシートの見出し */
const GSSDB_INDEX_HEADERS = Object.freeze(["sheet_name", "column", "from", "to", "entries"]);

/** 1 ページの entries の長さの目安（文字）。1 つのセルに入るのは 50,000 文字まで */
const GSSDB_INDEX_PAGE_CHARS = 10000;

/** まだ索引に無い行がこの数たまったら、まとめて索引に入れる */
const GSSDB_INDEX_TAIL_ROWS = 100;

/** 数値の値を探すときの余裕（シートに書いて読み直した from・to が、小数の端でずれても、隣のページを読み落とさないように） */
const GSSDB_INDEX_MARGIN = 1e-6;

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {number|string} GssdbIndexKey 索引の値（日付・日時は通し番号）
 * @typedef {any[]} GssdbIndexEntry [値, 行番号, ID]
 * @typedef {{ low: GssdbIndexKey|null, high: GssdbIndexKey|null }} GssdbIndexSpan 探す値の範囲（どちらの端も含む。null は限りなし）
 * @typedef {{ from: GssdbIndexKey|null, to: GssdbIndexKey|null }} GssdbIndexBounds ページの受け持つ範囲（null は限りなし）
 * @typedef {GssdbIndexBounds & { row: number, entries: GssdbIndexEntry[] }} GssdbIndexPage row: 索引のシートの行番号
 * @typedef {{ stateRow: number, columns: { [column: string]: (GssdbIndexBounds & { row: number })[] } }} GssdbIndexGuide
 *   1 つのデータのシートの案内。stateRow: 最後の行の記録の行番号（無ければ 0）。columns: 列の見出し → ページ（from の順）
 * @typedef {{ row: number, lastRow: number, lastId: string }} GssdbIndexState
 *   索引に載せた最後の行（lastRow・lastId。まだ無ければ 1・""）と、その記録がある索引のシートの行番号（row）
 */

/**
 * @param {GssdbDef} def
 * @return {string}
 */
function gssdb_indexSheetName_(def) {
  return def.indexSheetName || "_gssdb_index";
}

/**
 * 索引のある表がある定義か
 * @param {GssdbDef} def
 */
function gssdb_hasIndexes_(def) {
  return Object.values(def.tables).some((t) => !!t.indexes && t.indexes.length > 0);
}

/**
 * 索引の列（定義の indexes を確かめる）。索引があれば、先頭に ID の列を足す
 * @param {GssdbTableDef} def
 * @param {GssdbColumn[]} columns
 * @return {GssdbColumn[]}
 */
function gssdb_indexColumnsOf_(def, columns) {
  const where = `表「${def.sheetName}」`;
  if (def.index) {
    throw new Error(`${where}: index は indexes に変わりました（indexes: [{ column: "${def.index.column}" }] のように書く。key は要りません）。`);
  }
  if (def.indexes === undefined) return [];
  if (!Array.isArray(def.indexes) || def.indexes.some((x) => !x || typeof x !== "object" || typeof x.column !== "string" || Object.keys(x).length !== 1)) {
    throw new Error(`${where}: indexes には、{ column: 列の key } を並べてください（1 つの索引に 1 つ）。`);
  }
  if (!def.indexes.length) return [];
  if (!def.versioned) {
    throw new Error(`${where}: 索引（indexes）は versioned の表だけに使えます。`);
  }
  if (def.cached) {
    throw new Error(`${where}: 索引のある表はキャッシュできません（cached を外してください）。`);
  }
  const keys = def.indexes.map((x) => x.column);
  for (const key of keys) {
    const col = columns.find((c) => c.key === key);
    if (!col) throw new Error(`${where}: 索引の列「${key}」がありません。`);
    if (!GSSDB_RANGE_TYPES.includes(col.base)) {
      throw new Error(`${where}: 索引の列「${key}」（型 ${col.type}）は索引に使えません（数値・日付・日時・文字の列だけ）。`);
    }
  }
  if (new Set(keys).size !== keys.length) {
    throw new Error(`${where}: indexes に同じ列が 2 つあります。`);
  }
  return ["id", ...keys.filter((key) => key !== "id")].map((key) => columns.find((c) => c.key === key));
}

/**
 * 索引のシートを空にして、見出しを書く（無ければ作って隠す）。索引を作り直す前に使うので SpreadsheetApp で書く。
 * 前の版の形の索引も、ここで消える
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {boolean} 作ったか
 */
function gssdb_resetIndexSheet_(def, ss) {
  const name = gssdb_indexSheetName_(def);
  const existing = ss.getSheetByName(name);
  const sheet = existing || ss.insertSheet(name);
  sheet.clear();
  sheet.getRange(1, 1, 1, GSSDB_INDEX_HEADERS.length).setValues([[...GSSDB_INDEX_HEADERS]]);
  sheet.setFrozenRows(1);
  sheet.hideSheet();
  SpreadsheetApp.flush();   // このあと Sheets API で書くので、書いた見出しを反映しておく
  return !existing;
}

// ---------- 値の順 ----------

/**
 * レコードの値 → 索引の値（空は null）。日付は通し番号（秒まで）にする。セルを読んだ Date と、条件に渡した Date が、同じ数になる
 * @param {any} value
 * @return {GssdbIndexKey|null}
 */
function gssdb_indexKey_(value) {
  if (value === null || value === undefined || value === "") return null;
  const key = value instanceof Date ? gssdbDateToSerial_(value) : value;
  if (typeof key === "string" || (typeof key === "number" && Number.isFinite(key))) return key;
  throw new Error(`索引に使えない値です（${gssdb_kindOf_(value)}: ${value}）。数値・日付・日時・文字だけ使えます。`);
}

/**
 * 索引の値の順（数値、文字の順。同じ種類の中は gssdb_compareValues_ と同じ順）
 * @param {GssdbIndexKey} a
 * @param {GssdbIndexKey} b
 * @return {number}
 */
function gssdb_compareKeys_(a, b) {
  if (typeof a !== typeof b) return typeof a === "number" ? -1 : 1;
  return a < b ? -1 : a > b ? 1 : 0;
}

/**
 * low 以上・high 以下の範囲（数値は、少し広げる）
 * @param {GssdbIndexKey|null} low null なら限りなし
 * @param {GssdbIndexKey|null} high null なら限りなし
 * @return {GssdbIndexSpan}
 */
function gssdb_indexSpan_(low, high) {
  return { low: typeof low === "number" ? low - GSSDB_INDEX_MARGIN : low, high: typeof high === "number" ? high + GSSDB_INDEX_MARGIN : high };
}

/**
 * outer が inner を含むか
 * @param {GssdbIndexSpan} outer
 * @param {GssdbIndexSpan} inner
 */
function gssdb_spanContains_(outer, inner) {
  return (outer.low === null || (inner.low !== null && gssdb_compareKeys_(outer.low, inner.low) <= 0))
    && (outer.high === null || (inner.high !== null && gssdb_compareKeys_(inner.high, outer.high) <= 0));
}

/**
 * 値が、範囲のどれかに入るか（空の値は入らない）
 * @param {GssdbIndexKey|null} key
 * @param {GssdbIndexSpan[]} spans
 */
function gssdb_inSpans_(key, spans) {
  return key !== null && spans.some((span) => gssdb_spanContains_(span, { low: key, high: key }));
}

// ---------- ページ ----------

/**
 * ページが、値の範囲と重なるか
 * @param {GssdbIndexBounds} page
 * @param {GssdbIndexSpan} span
 */
function gssdb_pageOverlaps_({ from, to }, { low, high }) {
  if (from !== null && high !== null && gssdb_compareKeys_(from, high) > 0) return false;
  if (to === null || low === null) return true;
  const order = gssdb_compareKeys_(low, to);
  return order < 0 || (order === 0 && from === to);
}

/**
 * ページ（from の順）が、値の範囲をすき間なく覆うか。分けられたあとの古い案内で読むと、覆わなくなる
 * @param {GssdbIndexBounds[]} pages
 * @param {GssdbIndexSpan} span
 */
function gssdb_pagesCover_(pages, span) {
  const used = pages.filter((p) => gssdb_pageOverlaps_(p, span));
  if (!used.length) return false;
  const [first, last] = [used[0], used[used.length - 1]];
  return (first.from === null || (span.low !== null && gssdb_compareKeys_(first.from, span.low) <= 0))
    && (last.to === null || (span.high !== null && gssdb_compareKeys_(span.high, last.to) < 0))
    && used.every((p, i) => i === 0 || p.from === used[i - 1].to);
}

/**
 * from の順に並べる（同じ from なら、その値だけのページが先）
 * @template {GssdbIndexBounds} T
 * @param {T[]} pages
 * @return {T[]}
 */
function gssdb_sortPages_(pages) {
  const single = (/** @type {GssdbIndexBounds} */ p) => (p.from === p.to ? 0 : 1);
  return pages.sort((a, b) => {
    if (a.from === null || b.from === null) return (a.from === null ? 0 : 1) - (b.from === null ? 0 : 1);
    return gssdb_compareKeys_(a.from, b.from) || single(a) - single(b);
  });
}

/**
 * entries を、値の順（同じ値は行の順）に並べる
 * @param {GssdbIndexEntry[]} entries
 * @return {GssdbIndexEntry[]}
 */
function gssdb_sortEntries_(entries) {
  return entries.sort((a, b) => gssdb_compareKeys_(a[0], b[0]) || a[1] - b[1]);
}

/**
 * entries が GSSDB_INDEX_PAGE_CHARS 文字までになるように、ページを分ける（真ん中に近い、値の変わり目で）
 * @param {GssdbIndexBounds & { entries: GssdbIndexEntry[] }} page entries は並べてあること
 * @return {(GssdbIndexBounds & { entries: GssdbIndexEntry[] })[]} from の順
 */
function gssdb_splitPage_({ from, to, entries }) {
  if (entries.length < 2 || JSON.stringify(entries).length <= GSSDB_INDEX_PAGE_CHARS) return [{ from, to, entries }];
  const middle = Math.ceil(entries.length / 2);
  const key = entries[0][0];
  if (key === entries[entries.length - 1][0]) {
    // 1 つの値だけで長いとき。from がその値でなければ、先にその値から始まるページに分ける
    if (from !== key) return [{ from, to: key, entries: [] }, ...gssdb_splitPage_({ from: key, to, entries })];
    return [...gssdb_splitPage_({ from: key, to: key, entries: entries.slice(0, middle) }),
      ...gssdb_splitPage_({ from: key, to, entries: entries.slice(middle) })];
  }
  let at = 0;
  for (let i = 1; i < entries.length; i++) {
    if (entries[i][0] !== entries[i - 1][0] && (at === 0 || Math.abs(i - middle) < Math.abs(at - middle))) at = i;
  }
  const boundary = entries[at][0];
  return [...gssdb_splitPage_({ from, to: boundary, entries: entries.slice(0, at) }),
    ...gssdb_splitPage_({ from: boundary, to, entries: entries.slice(at) })];
}

// ---------- シートの値 ----------

/**
 * 索引のシートに書く、1 ページの行
 * @param {string} sheetName
 * @param {string} column 列の見出し
 * @param {GssdbIndexBounds & { entries: GssdbIndexEntry[] }} page
 * @return {any[]}
 */
function gssdb_pageRow_(sheetName, column, { from, to, entries }) {
  return [sheetName, column, from ?? "", to ?? "", JSON.stringify(entries)];
}

/**
 * 索引のシートに書く、最後の行の記録の行
 * @param {string} sheetName
 * @param {number} lastRow
 * @param {string|number} lastId
 * @return {any[]}
 */
function gssdb_stateRow_(sheetName, lastRow, lastId) {
  return [sheetName, "", "", "", JSON.stringify({ last_row: lastRow, last_id: lastId })];
}

/**
 * 案内（索引のシートの A〜D 列の 2 行目から）の、1 つのデータのシートの分。形が違う（前の版の索引など）なら、stateRow が 0 になる
 * @param {string} sheetName
 * @param {any[][]} values
 * @return {GssdbIndexGuide}
 */
function gssdb_parseGuide_(sheetName, values) {
  /** @type {GssdbIndexGuide} */
  const guide = { stateRow: 0, columns: {} };
  values.forEach((cells, i) => {
    const [name, column, from, to] = gssdb_padRow_(cells, 4);
    if (name !== sheetName) return;
    if (column === "") {
      guide.stateRow = i + 2;
      return;
    }
    if (!Object.prototype.hasOwnProperty.call(guide.columns, column)) guide.columns[column] = [];
    guide.columns[column].push({ row: i + 2, from: from === "" ? null : from, to: to === "" ? null : to });
  });
  Object.values(guide.columns).forEach(gssdb_sortPages_);
  return guide;
}

/**
 * 最後の行の記録の行 → 記録（このデータのシートの記録でなければ null）
 * @param {string} sheetName
 * @param {number} row 索引のシートの行番号
 * @param {any[]|undefined} values
 * @return {GssdbIndexState|null}
 */
function gssdb_parseState_(sheetName, row, values) {
  const cells = gssdb_padRow_(values, GSSDB_INDEX_HEADERS.length);
  const state = cells[0] === sheetName && cells[1] === "" ? gssdb_parseJson_(cells[4]) : null;
  return state && Number.isInteger(state.last_row) && state.last_row >= 1 ? { row, lastRow: state.last_row, lastId: String(state.last_id ?? "") } : null;
}

/**
 * ページの行 → ページ（このデータのシート・列のページでない・壊れているなら null）
 * @param {string} sheetName
 * @param {string} column 列の見出し
 * @param {number} row 索引のシートの行番号
 * @param {any[]|undefined} values
 * @return {GssdbIndexPage|null}
 */
function gssdb_parsePage_(sheetName, column, row, values) {
  const [name, own, from, to, text] = gssdb_padRow_(values, GSSDB_INDEX_HEADERS.length);
  const entries = name === sheetName && own === column ? gssdb_parseJson_(text) : null;
  return Array.isArray(entries) ? { row, from: from === "" ? null : from, to: to === "" ? null : to, entries } : null;
}

/**
 * @param {any} text
 * @return {any} 読めなければ null
 */
function gssdb_parseJson_(text) {
  try {
    return JSON.parse(text);
  } catch (e) {
    return null;
  }
}

// ---------- 案内のキャッシュ ----------
// 案内が古くても、読んだページの from・to で気づいて読み直せる（gssdb_loadPages_）ので、消し忘れ・消すのと入れるのの前後があっても結果は正しい

/**
 * @param {GssdbTable} leaf
 * @return {string}
 */
function gssdb_guideCacheKey_(leaf) {
  const prefix = (leaf.dbDef_.cache && leaf.dbDef_.cache.prefix) || "gssdb:v1:";
  return `${prefix}${leaf.spreadsheetId_()}:${gssdb_indexSheetName_(leaf.dbDef_)}:${leaf.def.sheetName}`;
}

/**
 * 案内 → キャッシュに入れる文字列。CacheService の 1 件の上限（100KB）に大きな表の案内も収まるよう、1 ページを [行番号, from] に詰める。
 * to は次のページの from と同じなので省く（最後のページと、つながっていないところは [行番号, from, to]）
 * @param {GssdbIndexGuide} guide
 * @return {string}
 */
function gssdb_packGuide_({ stateRow, columns }) {
  const packed = Object.entries(columns).map(([column, pages]) => [column, pages.map(({ row, from, to }, i) => (
    i + 1 < pages.length && pages[i + 1].from === to ? [row, from] : [row, from, to]))]);
  return JSON.stringify([stateRow, packed]);
}

/**
 * gssdb_packGuide_ の文字列 → 案内
 * @param {string|undefined} text
 * @return {GssdbIndexGuide|null} 無い・形が違うなら null
 */
function gssdb_unpackGuide_(text) {
  const parsed = gssdb_parseJson_(text || "null");
  if (!Array.isArray(parsed)) return null;
  const [stateRow, packed] = parsed;
  return { stateRow, columns: Object.fromEntries(packed.map(([column, pages]) => [column,
    pages.map(([row, from, to], i) => ({ row, from, to: to === undefined ? pages[i + 1][1] : to }))])) };
}

/**
 * この実行の中で案内を読んでいない表に、キャッシュの案内を入れる
 * @param {GssdbTable[]} leaves
 * @return {GssdbTable[]} まだ案内が無い表
 */
function gssdb_useCachedGuides_(leaves) {
  const need = leaves.filter((leaf) => !leaf.guide_);
  const usable = need.filter(gssdb_cacheEnabled_);
  if (usable.length) {
    try {
      const got = CacheService.getScriptCache().getAll(usable.map(gssdb_guideCacheKey_)) || {};
      usable.forEach((leaf) => {
        const guide = gssdb_unpackGuide_(got[gssdb_guideCacheKey_(leaf)]);
        if (guide) leaf.guide_ = guide;
      });
    } catch (e) {
      console.warn(`索引の案内のキャッシュを読めませんでした（シートから読みます）: ${e.message}`);
    }
  }
  return need.filter((leaf) => !leaf.guide_);
}

/**
 * シートから読んだ案内をキャッシュに入れる（索引がまだ無い表の案内は入れない）
 * @param {GssdbTable[]} leaves
 */
function gssdb_saveGuides_(leaves) {
  const usable = leaves.filter((leaf) => leaf.guide_ && leaf.guide_.stateRow && gssdb_cacheEnabled_(leaf));
  if (!usable.length) return;
  try {
    CacheService.getScriptCache().putAll(
      Object.fromEntries(usable.map((leaf) => [gssdb_guideCacheKey_(leaf), gssdb_packGuide_(leaf.guide_)])), GSSDB_CACHE_SECONDS);
  } catch (e) {
    console.warn(`索引の案内をキャッシュに入れられませんでした（次もシートから読みます）: ${e.message}`);
  }
}

/**
 * 案内を捨てる（この実行の中のものと、キャッシュ）
 * @param {GssdbTable[]} leaves
 */
function gssdb_forgetGuides_(leaves) {
  if (!leaves.length) return;
  leaves.forEach((leaf) => { leaf.guide_ = null; });
  try {
    CacheService.getScriptCache().removeAll(leaves.map(gssdb_guideCacheKey_));
  } catch (e) {
    console.warn(`索引の案内のキャッシュを消せませんでした（古ければ、読むときに読み直します）: ${e.message}`);
  }
}
