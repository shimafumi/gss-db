/**
 * 連番の採番（system.id.generate が sequential の表。ADR 0017）。表ごとに、最後に発行した番号を隠しシートに持つ。
 *
 * - 本体のスプレッドシートの隠しシート（定義の sequenceSheetName。既定「_gssdb_sequences」）に、表ごとに 1 行。
 *   区画の表も、全部の区画で 1 つの番号を使う。スクリプトプロパティには置かない（スプレッドシートを複製・差し替えすると、番号がデータとずれるため）。
 * - 番号を読んでから進めるまでは、必ず全員共通のスクリプトのロックの中で行う（本人のロックだけでは、ほかの人と同じ番号になる）。
 *   読んだ番号は使い回さず、そのたびにシートから読み直す。
 * - 番号は、行を書く前か、同じリクエストで進める。行の書き込みが失敗しても、欠番になるだけで重複しない。番号は戻さない。
 * - 記録の行が無ければ 1 から始めずに GssdbError（今ある行と重複するため）。行を作るのは DB の準備、直すのは DB の準備と索引の作り直し。
 */

/** 採番の記録の見出し */
const GSSDB_SEQUENCE_HEADERS = Object.freeze(["table", "last_id"]);

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ last: number, row: number }} GssdbSequenceState last: 最後に発行した番号。row: 記録のシートの行番号
 * @typedef {{ sheet_: () => GoogleAppsScript.Spreadsheet.Sheet, spreadsheetId_: () => string }} GssdbSheetSource
 *   Sheets API で読み書きするシート（表か、採番の記録）
 */

/**
 * @param {GssdbDef} def
 * @return {string}
 */
function gssdb_sequenceSheetName_(def) {
  return def.sequenceSheetName || "_gssdb_sequences";
}

/**
 * 連番の表か
 * @param {GssdbTableDef} tableDef
 */
function gssdb_isSequential_(tableDef) {
  return tableDef.versioned && gssdb_idGeneratorOf_(tableDef) === "sequential";
}

/**
 * 連番の表がある定義か
 * @param {GssdbDef} def
 */
function gssdb_hasSequences_(def) {
  return Object.values(def.tables).some(gssdb_isSequential_);
}

/**
 * 採番の記録のシート（無ければ作って隠す）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {boolean} 作ったか
 */
function gssdb_ensureSequenceSheet_(def, ss) {
  return gssdb_ensureHiddenSheet_(ss, gssdb_sequenceSheetName_(def), GSSDB_SEQUENCE_HEADERS);
}

/** 1 つの表の採番の記録。フレームワークの中だけで使う（使う側は table.reserveIds を使う） */
class GssdbSequence {
  /**
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet 本体のスプレッドシート
   * @param {GssdbDef} dbDef
   * @param {string} tableName 表の定義の sheetName
   */
  constructor(spreadsheet, dbDef, tableName) {
    this.spreadsheet_ = spreadsheet;
    this.dbDef_ = dbDef;
    this.sheetName_ = gssdb_sequenceSheetName_(dbDef);
    this.tableName_ = tableName;
  }

  /** @return {string} */
  spreadsheetId_() {
    return this.spreadsheet_.getId();
  }

  /** @return {GoogleAppsScript.Spreadsheet.Sheet} */
  sheet_() {
    const sheet = this.spreadsheet_.getSheetByName(this.sheetName_);
    if (!sheet) {
      throw new GssdbError(`採番の記録のシート「${this.sheetName_}」がありません。${gssdb_prepareHint_(this.dbDef_)}`);
    }
    return sheet;
  }

  /** 読む範囲（シート全体。表の数だけの行しか無い） */
  range_() {
    return gssdbQuoteSheetName_(this.sheetName_);
  }

  /**
   * 記録のシートの見出しの位置
   * @param {any[][]} values
   * @return {number[]} GSSDB_SEQUENCE_HEADERS の順
   */
  positions_(values) {
    const headers = (values[0] || []).map(gssdb_normalizeHeader_);
    const at = GSSDB_SEQUENCE_HEADERS.map((h) => headers.indexOf(h));
    if (at.some((i) => i < 0)) {
      throw new GssdbError(`採番の記録のシート「${this.sheetName_}」に列がありません（${GSSDB_SEQUENCE_HEADERS.join("・")} が要ります）。`);
    }
    return at;
  }

  /**
   * 記録のシートの値から、この表の行を探す。同じ表の行がいくつかあれば、番号がいちばん大きい行（重複させないため）。
   * 番号が正しくない行の last は NaN
   * @param {any[][]} values
   * @return {GssdbSequenceState|null}
   */
  find_(values) {
    const [tableAt, lastAt] = this.positions_(values);
    /** @type {GssdbSequenceState|null} */
    let found = null;
    for (let i = 1; i < values.length; i++) {
      const cells = values[i] || [];
      if (String(cells[tableAt] ?? "").trim() !== this.tableName_) continue;
      const value = cells[lastAt];
      const last = Number.isSafeInteger(value) && value >= 0 ? value : NaN;
      if (!found || Number.isNaN(last) || last > found.last) found = { last, row: i + 1 };
      if (Number.isNaN(last)) break;
    }
    return found;
  }

  /**
   * 読んだ値 → 今の番号。行が無い・番号が正しくなければ GssdbError
   * @param {any[][]} values
   * @return {GssdbSequenceState}
   */
  parse_(values) {
    const state = this.find_(values);
    if (!state || Number.isNaN(state.last)) {
      throw new GssdbError(`採番の記録のシート「${this.sheetName_}」に、表「${this.tableName_}」の正しい番号がありません。${state ? gssdb_rebuildHint_(this.dbDef_) : gssdb_prepareHint_(this.dbDef_)}`);
    }
    return state;
  }

  /**
   * ID の無い行に、続きの番号を付ける（書かない。書くのは writeRequest_ のリクエスト）。
   * 渡された ID は正の整数だけ。まだ発行していない番号は Error（あとで同じ番号を発行してしまうため）
   * @param {{ [key: string]: any }[]} records
   * @param {GssdbSequenceState} state 進めた番号を入れる
   * @param {{ adopt?: boolean }} [options] adopt: 発行していない番号も受け入れ、番号をその最大まで進める（replaceAll。移行のため）
   * @return {{ [key: string]: any }[]}
   */
  assign_(records, state, { adopt = false } = {}) {
    const seen = new Set();
    for (const { id } of records) {
      if (!gssdb_hasId_(id)) continue;
      gssdb_assertNumericId_(this.tableName_, id);
      if (seen.has(id)) throw new Error(`表「${this.tableName_}」: 足す行に、同じ ID「${id}」が複数あります。`);
      seen.add(id);
      if (id > state.last) {
        if (!adopt) {
          throw new Error(`表「${this.tableName_}」: ID「${id}」は、まだ発行していない番号です（ID を省くか、reserveIds で取った番号を渡してください）。`);
        }
      }
    }
    if (adopt) state.last = [...seen].reduce((max, id) => Math.max(max, id), state.last);
    return records.map((r) => (gssdb_hasId_(r.id) ? r : { ...r, id: ++state.last }));
  }

  /**
   * 番号を書くリクエスト（spreadsheets.batchUpdate）
   * @param {any[][]} values 読んだ記録のシート（見出しの位置を引く）
   * @param {GssdbSequenceState} state
   */
  writeRequest_(values, state) {
    return gssdb_cellRequest_(this.sheet_().getSheetId(), { last_id: this.positions_(values)[1] }, state.row, "last_id", state.last);
  }

  /**
   * 番号を count 個進め、取った番号を返す（読み込み 1 回・書き込み 1 回）
   * @param {number} count
   * @return {number[]}
   */
  reserve_(count) {
    if (!Number.isSafeInteger(count) || count < 1) {
      throw new Error(`reserveIds: 取る数は 1 以上の整数にしてください（${count}）。`);
    }
    return gssdbWithScriptLock_(() => {
      const values = gssdb_batchGetMany_([{ table: this, ranges: [this.range_()] }])[0][0];
      const state = this.parse_(values);
      const first = state.last + 1;
      state.last += count;
      gssdb_batchUpdate_("reserveIds", [this], [this.spreadsheetId_()], [this.writeRequest_(values, state)]);
      return Array.from({ length: count }, (_, i) => first + i);
    });
  }

  /**
   * DB の準備・索引の作り直し: 番号を、今ある行（削除の行を含む）のいちばん大きい ID 以上にする（行が無ければ作る。番号は小さくしない）
   * @param {GssdbTable[]} tables ID を調べる表（区画の表は全部の区画）
   * @return {string} 結果の行
   */
  sync_(tables) {
    return gssdbWithScriptLock_(() => {
      gssdb_loadHeaders_(tables);
      const [[values], ...columns] = gssdb_batchGetMany_([{ table: this, ranges: [this.range_()] },
        ...tables.map((t) => ({ table: t, ranges: [t.idColumnRanges_(t.layout_())[0]] }))]);
      let max = 0;
      tables.forEach((t, i) => columns[i][0].forEach((cells, k) => {
        const id = (cells || [])[0];
        if (!gssdb_hasId_(id)) return;
        if (!gssdb_isNumericId_(id)) {
          throw new GssdbError(`シート「${t.def.sheetName}」の ${k + 2} 行目の ID「${id}」が正の整数ではありません。`
            + "連番にする表は、先に今ある行の ID（と、その ID を持つほかの表の列）を番号に直してください。");
        }
        max = Math.max(max, id);
      }));
      const found = this.find_(values);
      const last = Math.max(max, (found && found.last) || 0);
      const [tableAt, lastAt] = this.positions_(values);
      if (!found) {
        const row = new Array(Math.max(tableAt, lastAt) + 1).fill("");
        row[tableAt] = this.tableName_;
        row[lastAt] = last;
        gssdb_batchUpdate_("採番の記録", [this], [this.spreadsheetId_()], [gssdb_appendCellsRequest_(this.sheet_().getSheetId(), [row])]);
      } else if (found.last !== last) {
        gssdb_batchUpdate_("採番の記録", [this], [this.spreadsheetId_()], [this.writeRequest_(values, { last, row: found.row })]);
      }
      return `${this.sheetName_}: ${this.tableName_} の最後の番号 ${last}`;
    }, 30000);
  }
}

/**
 * gssdbWriteBatch_ の追加に ID を付ける。連番の表は、採番の記録を 1 回でまとめて読む（スクリプトのロックの中で呼ぶ）。
 * 同じ表の分がいくつあっても、番号が続くようにする
 * @param {GssdbBatchPart[]} parts
 * @return {{ inserts: { [key: string]: any }[][], writes: { sequence: GssdbSequence, request: any }[] }}
 *   inserts: parts と同じ順の、ID を付けた追加。writes: 番号を書くリクエスト（表ごとに 1 つ）
 */
function gssdb_assignBatchIds_(parts) {
  const sequences = parts.map(({ table, inserts = [] }) => (inserts.length ? table.sequence_ : null));
  const used = sequences.filter((s) => s);
  const got = gssdb_batchGetMany_(used.map((s) => ({ table: s, ranges: [s.range_()] })));
  /** @type {Map<string, { sequence: GssdbSequence, values: any[][], state: GssdbSequenceState, before: number }>} */
  const byTable = new Map();
  const keyOf = (/** @type {GssdbSequence} */ s) => `${s.spreadsheetId_()}\n${s.tableName_}`;
  used.forEach((sequence, i) => {
    if (byTable.has(keyOf(sequence))) return;
    const state = sequence.parse_(got[i][0]);
    byTable.set(keyOf(sequence), { sequence, values: got[i][0], state, before: state.last });
  });
  const inserts = parts.map(({ table, inserts: rows = [] }, i) => (sequences[i]
    ? sequences[i].assign_(rows, byTable.get(keyOf(sequences[i])).state)
    : gssdb_fillIds_(table instanceof GssdbPartitionedTable ? table.template_ : table, rows)));
  const writes = [...byTable.values()].filter((x) => x.state.last !== x.before)
    .map(({ sequence, values, state }) => ({ sequence, request: sequence.writeRequest_(values, state) }));
  return { inserts, writes };
}
