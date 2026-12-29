/**
 * GAS のサービスのメモリ上のモック（表の読み書きに要るものだけ）。本物の GAS・スプレッドシートには繋がない。
 *
 * 対象: SpreadsheetApp・Sheets（高度なサービス）・CacheService・PropertiesService・LockService・Session・Utilities・Logger・Date。
 * 使う側は、ほかのサービス（DriveApp・HtmlService など）のモックを globals に足して使う:
 *   const mocks = createGasMocks();
 *   const gas = loadGas({ ...mocks.globals, DriveApp: myDriveMock }, { root });
 * フレームワークが新しい GAS の API を使ったら、ここに足す。
 */

const key = (r, c) => `${r},${c}`;
const isEmpty = (v) => v === '' || v === null || v === undefined;

class FakeRange {
  constructor(sheet, row, col, numRows = 1, numCols = 1) {
    if (row < 1 || col < 1 || numRows < 1 || numCols < 1) {
      throw new Error(`FakeRange: 範囲が不正です (${row}, ${col}, ${numRows}, ${numCols})`);
    }
    Object.assign(this, { sheet, row, col, numRows, numCols });
  }
  getValues() {
    const rows = [];
    for (let r = 0; r < this.numRows; r++) {
      const cols = [];
      for (let c = 0; c < this.numCols; c++) {
        const v = this.sheet.cells.get(key(this.row + r, this.col + c));
        cols.push(v === undefined ? '' : v);
      }
      rows.push(cols);
    }
    return rows;
  }
  /** 本物と同じく、配列の大きさが範囲と違えば例外 */
  setValues(values) {
    if (values.length !== this.numRows || values.some((r) => r.length !== this.numCols)) {
      throw new Error(`setValues: データの大きさ（${values.length} 行 × ${values[0] && values[0].length} 列）が範囲（${this.numRows} 行 × ${this.numCols} 列）と違います`);
    }
    this.sheet.setValuesCalls++;
    values.forEach((row, r) => row.forEach((v, c) => this.sheet.setCell(this.row + r, this.col + c, v)));
    return this;
  }
  setNumberFormat(format) {
    for (let c = 0; c < this.numCols; c++) this.sheet.columnFormats.set(this.col + c, format);
    return this;
  }
  /** 表示形式は列ごとに 1 つだけ持つ（行ごとの違い・行を足したときの引き継ぎは、本物で確かめる） */
  getNumberFormat() { return this.sheet.columnFormats.get(this.col) || 'General'; }
}

let sheetIdSeq = 0;

class FakeSheet {
  constructor(name) {
    this.name = name;
    this.sheetId = ++sheetIdSeq;
    this.cells = new Map();
    this.columnFormats = new Map();
    this.frozenRows = 0;
    this.maxRows = 1000;
    this.setValuesCalls = 0;
  }
  getName() { return this.name; }
  getSheetId() { return this.sheetId; }
  /** 本物と同じく、同じスプレッドシートに同じ名前のシートがあればエラー（parent は insertSheet で入れる） */
  setName(name) {
    if (this.parent && this.parent.sheets.some((s) => s !== this && s.name === name)) {
      throw new Error(`シート「${name}」はすでにあります`);
    }
    this.name = name;
    return this;
  }
  hideSheet() { this.hidden = true; return this; }
  isSheetHidden() { return !!this.hidden; }
  getRange(row, col, numRows, numCols) {
    this.getRangeCalls = (this.getRangeCalls || 0) + 1;
    if (typeof row === 'string') {
      // A1 表記は行全体（"1:1"）だけ対応。本物と同じく、シートの最大の列数の幅になる
      const m = /^(\d+):\1$/.exec(row);
      if (!m) throw new Error(`FakeSheet.getRange: 未対応の A1 表記 ${row}`);
      return new FakeRange(this, Number(m[1]), 1, 1, Math.max(this.getLastColumn(), 26));
    }
    return new FakeRange(this, row, col, numRows, numCols);
  }
  /** 本物と同じく、値のある最終行・最終列までの範囲（空のシートは A1） */
  getDataRange() { return this.getRange(1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  getMaxRows() { return this.maxRows; }
  setFrozenRows(n) { this.frozenRows = n; }
  getFrozenRows() { return this.frozenRows; }
  getLastRow() {
    let last = 0;
    for (const [k, v] of this.cells) if (!isEmpty(v)) last = Math.max(last, Number(k.split(',')[0]));
    return last;
  }
  getLastColumn() {
    let last = 0;
    for (const [k, v] of this.cells) if (!isEmpty(v)) last = Math.max(last, Number(k.split(',')[1]));
    return last;
  }
  clear() { this.cells.clear(); return this; }
  /** 行を削除し、下の行を 1 つ上に詰める（本物と同じく、シートの行数も 1 減る） */
  deleteRow(row) {
    this.maxRows = Math.max(this.maxRows - 1, 1);
    const moved = new Map();
    for (const [k, v] of this.cells) {
      const [r, c] = k.split(',').map(Number);
      if (r < row) moved.set(k, v); else if (r > row) moved.set(key(r - 1, c), v);
    }
    this.cells = moved;
    this.deletedRows = (this.deletedRows || []).concat(row);
    return this;
  }
  /** 続いた行を削除し、下の行を詰める（本物と同じく、シートの行数も減る） */
  deleteRows(rowPosition, howMany) {
    this.maxRows = Math.max(this.maxRows - howMany, 1);
    const moved = new Map();
    for (const [k, v] of this.cells) {
      const [r, c] = k.split(',').map(Number);
      if (r < rowPosition) moved.set(k, v); else if (r >= rowPosition + howMany) moved.set(key(r - howMany, c), v);
    }
    this.cells = moved;
    return this;
  }
  /** 列を削除し、右の列を 1 つ左に詰める（シートの形の変更で使う） */
  deleteColumn(col) {
    const moved = new Map();
    for (const [k, v] of this.cells) {
      const [r, c] = k.split(',').map(Number);
      if (c < col) moved.set(k, v); else if (c > col) moved.set(key(r, c - 1), v);
    }
    this.cells = moved;
    return this;
  }
  setCell(r, c, v) {
    if (isEmpty(v)) this.cells.delete(key(r, c)); else this.cells.set(key(r, c), v);
    if (r > this.maxRows) this.maxRows = r;
  }
  /** テスト用: rows（2 次元配列）を startRow 行目から書く */
  setRows(rows, startRow = 1) {
    rows.forEach((row, r) => row.forEach((v, c) => this.setCell(startRow + r, c + 1, v)));
    return this;
  }
  /** テスト用: 1 行目から最終行・最終列までの値 */
  dump() {
    const lastRow = this.getLastRow();
    const lastCol = this.getLastColumn();
    return lastRow ? this.getRange(1, 1, lastRow, lastCol).getValues() : [];
  }
}

class FakeSpreadsheet {
  constructor(id, name, sheets = []) {
    Object.assign(this, { id, name, sheets });
  }
  getId() { return this.id; }
  getName() { return this.name; }
  getUrl() { return `https://docs.google.com/spreadsheets/d/${this.id}/edit`; }
  getSpreadsheetTimeZone() { return this.timeZone || 'Asia/Tokyo'; }
  setSpreadsheetTimeZone(timeZone) { this.timeZone = timeZone; }
  getSheets() { return [...this.sheets]; }
  getSheetByName(name) { return this.sheets.find((s) => s.name === name) || null; }
  insertSheet(name) {
    if (this.getSheetByName(name)) throw new Error(`シート「${name}」はすでにあります`);
    const sheet = new FakeSheet(name);
    Object.defineProperty(sheet, 'parent', { value: this, enumerable: false });   // 循環するので列挙しない
    this.sheets.push(sheet);
    return sheet;
  }
  deleteSheet(sheet) {
    this.sheets = this.sheets.filter((s) => s !== sheet);
  }
}

/**
 * @param {{ scriptProperties?: object, others?: FakeSpreadsheet[], activeName?: string }} [options]
 *   others: openById・Sheets API で開けるほかのスプレッドシート。activeName: スクリプトが紐づくスプレッドシートの名前
 * @returns {{ globals: object, active: FakeSpreadsheet, others: FakeSpreadsheet[], created: FakeSpreadsheet[], logs: any[][],
 *   sleeps: number[], lock: object, userLock: object, session: { email: string }, scriptProperties: object, sheetsApi: object,
 *   cache: object, ui: { menus: object[] } }}
 *   テストで状態を作る・確かめるためのもの（lock.available・sheetsApi.fail・cache.fail・session.email などを書き換えてよい）
 */
function createGasMocks({ scriptProperties = {}, others = [], activeName = 'Spreadsheet' } = {}) {
  const active = new FakeSpreadsheet('TARGET_ID', activeName);
  const logs = [];
  /** Utilities.sleep で待った時間（ミリ秒。実際には待たない） */
  const sleeps = [];
  /**
   * GAS 側の Date。Date.now() だけ、sleep で待った時間の分だけ進める（本物の sleep と同じく、待つと時計が進む）。
   * new Date(...) はそのまま本物の Date を作る（テストの instanceof・deepEqual は変わらない）。
   */
  let sleptMs = 0;
  const GasDate = new Proxy(Date, {
    get: (target, k, receiver) => (k === 'now' ? () => target.now() + sleptMs : Reflect.get(target, k, receiver)),
  });
  const lock = { available: true, calls: [] };
  const userLock = { available: true, calls: [] };
  const session = { email: 'tester@example.com' };
  let uuidSeq = 0;
  /**
   * Sheets API（高度なサービス）の呼び出しの記録。fail を true にすると例外を投げる。
   * failNextBatchUpdate を true にすると、次の spreadsheets.batchUpdate を 1 回だけ（何も書かずに）失敗させる。
   * 読み書きはシートのセルを直接扱い、SpreadsheetApp の getRange の回数には数えない。
   */
  const sheetsApi = { calls: [], fail: false, failNextBatchUpdate: false };
  /**
   * CacheService（スクリプトのキャッシュ）。同じモックの中のすべての実行で共有する（本物と同じく利用者全員で共有）。
   * 有効期限は記録するだけで、時間では消えない。fail を true にすると例外を投げる。1 つの値は 100KB まで（本物と同じ）
   */
  const cache = { store: new Map(), ttl: new Map(), calls: [], fail: false };
  const cacheCall = (method, keys) => {
    cache.calls.push({ method, keys });
    if (cache.fail) throw new Error('Service error: CacheService');
  };
  const scriptCache = {
    get: (k) => { cacheCall('get', [k]); return cache.store.has(k) ? cache.store.get(k) : null; },
    getAll: (keys) => {
      cacheCall('getAll', keys);
      return Object.fromEntries(keys.filter((k) => cache.store.has(k)).map((k) => [k, cache.store.get(k)]));
    },
    put: (k, v, seconds) => scriptCache.putAll({ [k]: v }, seconds),
    putAll: (values, seconds) => {
      cacheCall('putAll', Object.keys(values));
      for (const [k, v] of Object.entries(values)) {
        if (String(v).length > 100 * 1024) throw new Error('Argument too large: value');
        cache.store.set(k, String(v));
        cache.ttl.set(k, seconds);
      }
    },
    remove: (k) => scriptCache.removeAll([k]),
    removeAll: (keys) => { cacheCall('removeAll', keys); keys.forEach((k) => { cache.store.delete(k); cache.ttl.delete(k); }); },
  };
  /** SpreadsheetApp.getUi のメニュー（addToUi したものを記録する） */
  const ui = { menus: [] };
  /** SpreadsheetApp.create で作ったスプレッドシート */
  const created = [];
  let createdSeq = 0;
  /** 本物の UNFORMATTED_VALUE ＋ SERIAL_NUMBER と同じく、日付は通し番号（1899/12/30 を 0 とする日数）にする */
  const toSerial = (d) => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) - Date.UTC(1899, 11, 30)) / 86400000;
  /** ID のスプレッドシート。無ければ message の例外（本物と同じく、Sheets API と SpreadsheetApp でメッセージが違う） */
  const spreadsheetOf = (id, message = `Requested entity was not found: ${id}`) => {
    const ss = [active, ...others].find((s) => s.id === id);
    if (!ss) throw new Error(message);
    return ss;
  };
  const colNo = (letters) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const colLetter = (no) => { let s = ''; for (let n = no; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  /**
   * A1 表記の範囲を解く。対応: 'シート'（全体）・'シート'!5:5（行）・'シート'!C2:C（列の 2 行目から下）・'シート'!A5:Z5（矩形）・'シート'!A1（セル）。
   * r2・c2 が null のときは、値のある最終行・最終列まで
   */
  const parseA1 = (spreadsheetId, a1) => {
    const m = /^'((?:[^']|'')*)'(?:!(.+))?$/.exec(a1);
    if (!m) throw new Error(`Unable to parse range: ${a1}`);
    const sheet = spreadsheetOf(spreadsheetId).getSheetByName(m[1].replace(/''/g, "'"));
    if (!sheet) throw new Error(`Unable to parse range: ${a1}`);
    const part = m[2];
    if (!part) return { sheet, r1: 1, c1: 1, r2: null, c2: null };
    let p = /^(\d+):(\d+)$/.exec(part);
    if (p) return { sheet, r1: Number(p[1]), c1: 1, r2: Number(p[2]), c2: null };
    p = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+)?)?$/.exec(part);
    if (p) {
      return { sheet, r1: Number(p[2]), c1: colNo(p[1]),
        r2: p[3] ? (p[4] ? Number(p[4]) : null) : Number(p[2]), c2: p[3] ? colNo(p[3]) : colNo(p[1]) };
    }
    throw new Error(`FakeSheets: 未対応の A1 表記 ${a1}`);
  };
  /** 本物と同じく、行の末尾の空のセルと、末尾の空行は返さない */
  const readRange = ({ sheet, r1, c1, r2, c2 }) => {
    const lastRow = r2 ?? sheet.getLastRow();
    const lastCol = c2 ?? sheet.getLastColumn();
    const values = [];
    for (let r = r1; r <= lastRow; r++) {
      const row = [];
      for (let c = c1; c <= lastCol; c++) {
        const v = sheet.cells.get(key(r, c));
        row.push(v === undefined ? '' : v instanceof Date ? toSerial(v) : v);
      }
      while (row.length && isEmpty(row[row.length - 1])) row.pop();
      values.push(row);
    }
    while (values.length && values[values.length - 1].length === 0) values.pop();
    return values;
  };
  /** 本物の RAW と同じく、値はそのまま書く（"" は空のセル、null はそのセルを飛ばす） */
  const writeRows = (sheet, r1, c1, rows) => {
    rows.forEach((row, r) => row.forEach((v, c) => { if (v !== null) sheet.setCell(r1 + r, c1 + c, v); }));
  };
  /** A1 表記の範囲に行を書く。本物と同じく、範囲より大きければ例外 */
  const writeRange = (spreadsheetId, range, rows) => {
    const { sheet, r1, c1, r2, c2 } = parseA1(spreadsheetId, range);
    if (r2 !== null && c2 !== null && (rows.length > r2 - r1 + 1 || rows.some((r) => r.length > c2 - c1 + 1))) {
      throw new Error(`Requested writing within range [${range}], but tried writing to more rows or columns`);
    }
    writeRows(sheet, r1, c1, rows);
  };
  const record = (method, args) => {
    sheetsApi.calls.push({ method, ...args });
    if (sheetsApi.fail) throw new Error(`API call to sheets.spreadsheets.${method} failed`);
  };
  const globals = {
    Sheets: {
      Spreadsheets: {
        Values: {
          batchGet(spreadsheetId, { ranges, valueRenderOption, dateTimeRenderOption }) {
            record('batchGet', { spreadsheetId, ranges, valueRenderOption, dateTimeRenderOption });
            return {
              valueRanges: ranges.map((range) => {
                const parsed = parseA1(spreadsheetId, range);
                // 本物は、シートの行数（getMaxRows）より下から始まる範囲を、1 つでも含むと全体を失敗にする
                if (parsed.r1 > parsed.sheet.getMaxRows()) {
                  throw new Error(`Range (${range}) exceeds grid limits. Max rows: ${parsed.sheet.getMaxRows()}`);
                }
                const values = readRange(parsed);
                return values.length ? { range, values } : { range };
              }),
            };
          },
          /**
           * 本物は「表」を探してその次の行に書く。ここでは、値のある最終行の次の行に書く（表の途中に空行が無い前提）。
           * 本物と同じく、表は A 列から並ぶものとして A 列から書く
           */
          append(resource, spreadsheetId, range, { valueInputOption, insertDataOption } = {}) {
            record('append', { spreadsheetId, range, valueInputOption, insertDataOption, rows: resource.values.length });
            if (valueInputOption !== 'RAW') throw new Error('FakeSheets: append は RAW で書く前提');
            const { sheet } = parseA1(spreadsheetId, range);
            const start = Math.max(sheet.getLastRow(), 1) + 1;
            writeRows(sheet, start, 1, resource.values);
            const width = Math.max(...resource.values.map((r) => r.length));
            const end = start + resource.values.length - 1;
            return { updates: { updatedRange: `${range.replace(/!.*$/, '')}!A${start}:${colLetter(width)}${end}`, updatedRows: resource.values.length } };
          },
          update(resource, spreadsheetId, range, { valueInputOption } = {}) {
            record('update', { spreadsheetId, range, valueInputOption });
            if (valueInputOption !== 'RAW') throw new Error('FakeSheets: update は RAW で書く前提');
            writeRange(spreadsheetId, range, resource.values);
            return { updatedRange: range };
          },
          /** 複数の範囲をまとめて書く（update と同じ検査を範囲ごとに行う） */
          batchUpdate(resource, spreadsheetId) {
            record('valuesBatchUpdate', { spreadsheetId, valueInputOption: resource.valueInputOption, ranges: resource.data.map((d) => d.range) });
            if (resource.valueInputOption !== 'RAW') throw new Error('FakeSheets: batchUpdate は RAW で書く前提');
            for (const { range, values } of resource.data) writeRange(spreadsheetId, range, values);
            return { totalUpdatedRows: resource.data.length };
          },
          clear(resource, spreadsheetId, range) {
            record('clear', { spreadsheetId, range });
            const { sheet, r1, c1, r2, c2 } = parseA1(spreadsheetId, range);
            const lastRow = r2 ?? sheet.getLastRow();
            const lastCol = c2 ?? sheet.getLastColumn();
            for (let r = r1; r <= lastRow; r++) for (let c = c1; c <= lastCol; c++) sheet.cells.delete(key(r, c));
            return { clearedRange: range };
          },
        },
        /**
         * 行の削除（deleteDimension の ROWS）・最後への行の追加（appendDimension の ROWS）と、値の書き込み（appendCells・updateCells。
         * fields は userEnteredValue だけ）に対応。本物と同じく、1 つでも正しくないリクエストがあれば、どのリクエストも反映しない
         * （固定されていない行をすべて削除するリクエストもエラー）
         */
        batchUpdate(resource, spreadsheetId) {
          record('batchUpdate', { spreadsheetId, requests: resource.requests });
          if (sheetsApi.failNextBatchUpdate) {
            sheetsApi.failNextBatchUpdate = false;
            throw new Error('API call to sheets.spreadsheets.batchUpdate failed with error: Internal error');
          }
          const ss = spreadsheetOf(spreadsheetId);
          const sheetOf = (sheetId) => {
            const sheet = ss.sheets.find((s) => s.sheetId === sheetId);
            if (!sheet) throw new Error(`No grid with id: ${sheetId}`);
            return sheet;
          };
          const cellValue = (cell) => {
            const v = (cell || {}).userEnteredValue;
            if (!v) return '';
            if ('stringValue' in v) return v.stringValue;
            if ('numberValue' in v) return v.numberValue;
            if ('boolValue' in v) return v.boolValue;
            throw new Error(`FakeSheets: 未対応の userEnteredValue ${JSON.stringify(v)}`);
          };
          // 先に行数・値の形だけで確かめる（本物はリクエスト全体を取り消す）
          const rowsOf = new Map();
          resource.requests.forEach((req, i) => {
            const cells = req.appendCells || req.updateCells;
            if (cells) {
              if (cells.fields !== 'userEnteredValue') throw new Error('FakeSheets: appendCells・updateCells の fields は userEnteredValue だけ対応');
              sheetOf(req.appendCells ? cells.sheetId : cells.range.sheetId);
              cells.rows.forEach((row) => row.values.forEach(cellValue));
              return;
            }
            if (req.appendDimension && req.appendDimension.dimension === 'ROWS') {
              const sheet = sheetOf(req.appendDimension.sheetId);
              rowsOf.set(sheet, (rowsOf.get(sheet) ?? sheet.getMaxRows()) + req.appendDimension.length);
              return;
            }
            const range = req.deleteDimension && req.deleteDimension.range;
            if (!range || range.dimension !== 'ROWS') throw new Error('FakeSheets: batchUpdate は deleteDimension・appendDimension（ROWS）だけ対応');
            const sheet = sheetOf(range.sheetId);
            const rows = (rowsOf.get(sheet) ?? sheet.getMaxRows()) - (range.endIndex - range.startIndex);
            if (rows <= sheet.getFrozenRows()) {
              throw new Error(`Invalid requests[${i}].deleteDimension: 固定されていない行をすべて削除することはできません。`);
            }
            rowsOf.set(sheet, rows);
          });
          for (const req of resource.requests) {
            if (req.appendCells) {
              // 本物と同じく、値のある最後の行の次から書く（シートの行が足りなければ広げる）
              const sheet = sheetOf(req.appendCells.sheetId);
              const start = Math.max(sheet.getLastRow(), 1) + 1;
              req.appendCells.rows.forEach((row, r) => row.values.forEach((cell, c) => sheet.setCell(start + r, c + 1, cellValue(cell))));
              continue;
            }
            if (req.updateCells) {
              const { range, rows } = req.updateCells;
              const sheet = sheetOf(range.sheetId);
              rows.forEach((row, r) => row.values.forEach((cell, c) => {
                if (range.endColumnIndex !== undefined && range.startColumnIndex + c >= range.endColumnIndex) {
                  throw new Error('FakeSheets: updateCells の値が範囲より広い');
                }
                sheet.setCell(range.startRowIndex + r + 1, range.startColumnIndex + c + 1, cellValue(cell));
              }));
              continue;
            }
            if (req.appendDimension) {
              sheetOf(req.appendDimension.sheetId).maxRows += req.appendDimension.length;
              continue;
            }
            const range = req.deleteDimension.range;
            const sheet = sheetOf(range.sheetId);
            for (let row = range.endIndex; row > range.startIndex; row--) sheet.deleteRow(row);
          }
          return {};
        },
      },
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => active,
      openById: (id) => spreadsheetOf(id, `スプレッドシートが見つかりません: ${id}`),
      /** 新しいスプレッドシート（シート「シート1」が 1 つ）。openById・Sheets API からも開ける。作ったものは created に残す */
      create: (name, rows, columns) => {
        const ss = new FakeSpreadsheet(`created-ss-${++createdSeq}`, name, [new FakeSheet('シート1')]);
        ss.createdSize = { rows, columns };
        others.push(ss);
        created.push(ss);
        return ss;
      },
      flush: () => {},
      getUi: () => ({
        createMenu: (name) => {
          const menu = { name, items: [] };
          const builder = {
            addItem: (caption, fn) => { menu.items.push([caption, fn]); return builder; },
            addToUi: () => { ui.menus.push(menu); },
          };
          return builder;
        },
      }),
    },
    CacheService: { getScriptCache: () => scriptCache },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => scriptProperties[k] ?? null,
        setProperty: (k, v) => { scriptProperties[k] = v; },
        deleteProperty: (k) => { delete scriptProperties[k]; },
      }),
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => { lock.calls.push('tryLock'); return lock.available; },
        releaseLock: () => { lock.calls.push('release'); },
      }),
      // 本人のロック。本物は人ごとに別のロック（呼んだ人を calls に残す）
      getUserLock: () => ({
        tryLock: () => { userLock.calls.push(`tryLock:${session.email}`); return userLock.available; },
        releaseLock: () => { userLock.calls.push(`release:${session.email}`); },
      }),
    },
    Session: { getActiveUser: () => ({ getEmail: () => session.email }), getScriptTimeZone: () => 'Asia/Tokyo' },
    // getUuid は、本物と同じ UUIDv4 の形で、最後の 12 桁を呼んだ順の番号にする。sleep は待たずに、待った時間を残す
    Utilities: { getUuid: () => `00000000-0000-4000-8000-${String(++uuidSeq).padStart(12, '0')}`, sleep: (ms) => { sleeps.push(ms); sleptMs += ms; } },
    Logger: { log: (...args) => logs.push(args) },
    console,
    // テストで作った Date と GAS 側の instanceof Date を一致させる（vm の中は組み込みのクラスが別になるため）。
    // Date.now() は sleep の分だけ進む（上の GasDate）
    Date: GasDate,
  };
  return { globals, active, others, created, logs, sleeps, lock, userLock, session, scriptProperties, sheetsApi, cache, ui };
}

module.exports = { createGasMocks, FakeSheet, FakeSpreadsheet, FakeRange };
