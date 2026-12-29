/**
 * 複数の表にまたがる書き込み（どちらも spreadsheets.batchUpdate の 1 回のリクエスト。全部書くか、何も書かないか）と、
 * spreadsheets.batchUpdate のリクエストの部品。
 */

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ table: GssdbAnyTable, inserts?: { [key: string]: any }[],
 *             updates?: { id: string|number, changes: { [key: string]: any }, expectedVersion?: number }[] }} GssdbBatchPart
 * @typedef {{ ok: true, requests: any[], moves: GssdbIndexItem[], spreadsheetIds: string[], tables: GssdbTable[], inserted: GssdbRecord[], updated: GssdbRecord[],
 *             done: () => void, conflict?: undefined } | { ok: false, conflict: true, record: GssdbRecord }} GssdbBatchPlan
 *   gssdbWriteBatch_ の 1 つの表の分（表の batchPlan_ が作る）。moves: 索引に足す項目（索引の列の値を変える更新）。
 *   done: 書いたあとに、手元の読んだ内容を直す
 */

/**
 * 複数の表（同じスプレッドシートの、versioned の表）への行の追加と更新を、spreadsheets.batchUpdate の 1 回のリクエストで書く。
 * すべて書けるか、何も書かれないかのどちらかになる（1 回の操作で複数の行・表が変わるとき、途中で失敗して半端に残らないように）。
 *
 * - 読んだときの行番号に書く（フレームワークは行を消さないので、行の位置は動かない）。人がシートの行を消す・並べ替えると、違う行に書いてしまう。
 * - 版は、この実行の中で読んだ内容（readAll・readRange。ロックの中で読むこと。何も読んでいなければ readAll で読む）と比べる。
 *   1 行でも違えば、何も書かずに conflict を返す。
 * - readBy で要る行だけを読んだ表は、全部を読んだとは扱わない。更新する行が読んだ範囲に無ければ、全部を読んで比べる。
 * - 索引のある表は、全部は読まない。この実行の中で読んでいない行だけを、索引で読んで比べる（区画の表も同じ）。
 *   索引の列の値を変える更新があれば、中で全員共通のスクリプトのロックを取る（索引のページを読む 1 回が増える）。
 * - 区画の表（索引なし）は、読んだ区画の内容と比べる。読んだ区画に無い行の更新は Error（その行を含む範囲を readRange で読む）。
 *   区画のキーを変える更新は、前の区画の行を論理削除にし、新しい区画に同じ ID の行を足す（同じリクエストの中で）。
 *   足す行・移る行の区画が無ければ、先に作る（書き込みが失敗したら、空の区画が残るだけ）。
 * - 追加に ID が無ければ、定義の付け方（system.id.generate）で付ける（none は Error）。送り直しても二重にならないようにするなら、
 *   uuid の表で、画面で作った ID などを渡す。すでにある ID（消した行の ID も）は Error。区画の表は、読んだ区画の中で確かめる。
 * - 連番の表への追加は、中で全員共通のスクリプトのロックを取り、番号も同じ 1 回で進める
 *   （採番の記録が書く表と違うスプレッドシートにあれば、先に番号だけを進める。書き込みが失敗しても欠番になるだけ）。
 * - 追加は appendCells（値のある最後の行の次）、更新は updateCells（定義の列だけ。間に人が足した列には触らない）。
 *   文字は stringValue で書くので、RAW と同じく式・数値として読まれない。
 * - 違うスプレッドシートにまたがって書くことはできない（Error）。
 * - 書いたあとは、書いた表（区画）の読んだ内容を捨てる（追加した行の行番号は応答で分からないため。次に使うときに読み直す）。
 * @param {GssdbBatchPart[]} parts
 * @param {string} user onInsert・onUpdate に渡す
 * @param {{ now?: Date }} [options] now: onInsert・onUpdate に渡す時刻
 * @return {{ ok: true, inserted: GssdbRecord[][], updated: GssdbRecord[][] } | { ok: false, conflict: true, record: GssdbRecord }}
 *   inserted・updated は parts と同じ順。行番号（_row）は、更新した行（区画を移った行を除く）だけに入る
 */
function gssdbWriteBatch_(parts, user, { now = new Date() } = {}) {
  for (const { table } of parts) {
    if (!table.def.versioned) {
      throw new Error(`表「${table.def.sheetName}」は gssdbWriteBatch_ できません（versioned の表だけ）。`);
    }
  }
  const run = () => gssdb_writeBatch_(parts, user, now);
  return parts.some(({ table, inserts = [] }) => table.sequence_ && inserts.length) ? gssdbWithScriptLock_(run)
    : gssdb_withIndexLock_(parts.map(({ table, updates = [] }) => ({ table, changes: updates.map((u) => u.changes) })), run);
}

/**
 * gssdbWriteBatch_ の中身（連番の表への追加・索引の列の値を変える更新があれば、スクリプトのロックの中で呼ぶ）
 * @param {GssdbBatchPart[]} parts
 * @param {string} user
 * @param {Date} now
 * @return {{ ok: true, inserted: GssdbRecord[][], updated: GssdbRecord[][] } | { ok: false, conflict: true, record: GssdbRecord }}
 */
function gssdb_writeBatch_(parts, user, now) {
  const ids = gssdb_assignBatchIds_(parts);
  /** @type {GssdbBatchPlan[]} */
  const plans = [];
  for (const [i, { table, updates = [] }] of parts.entries()) {
    const plan = table.batchPlan_(ids.inserts[i], updates, user, now);
    if (plan.ok === false) {
      return plan;
    }
    plans.push(plan);
  }
  const written = /** @type {(GssdbBatchPlan & { ok: true })[]} */ (plans);
  const requests = written.flatMap((p) => p.requests);
  if (requests.length) {
    const targets = written.flatMap((p) => p.spreadsheetIds);
    const spreadsheetId = gssdb_oneSpreadsheetId_("gssdbWriteBatch_", targets);
    requests.push(...gssdb_moveRequests_(written.flatMap((p) => p.moves)));
    const together = ids.writes.filter((w) => w.sequence.spreadsheetId_() === spreadsheetId);
    for (const { sequence, request } of ids.writes.filter((w) => !together.includes(w))) {
      gssdb_batchUpdate_("gssdbWriteBatch_", [sequence], [sequence.spreadsheetId_()], [request]);
    }
    gssdb_batchUpdate_("gssdbWriteBatch_", [...written.flatMap((p) => p.tables), ...together.map((w) => w.sequence)], targets,
      [...together.map((w) => w.request), ...requests]);
    written.forEach((p) => p.done());
  }
  return { ok: true, inserted: written.map((p) => p.inserted), updated: written.map((p) => p.updated) };
}

/**
 * gssdbWriteBatch_ の前に全部を読むか（索引の無い区画の表を、readBy で要る行だけを読んだ表で、更新する行が、読んだ範囲に無いとき。
 * readBy は読んだ範囲の外の行も返すので、その行の更新を「範囲にありません」にしないため）
 * @param {GssdbAnyTable} table
 * @param {GssdbRecord[]} records 読んだ範囲のレコード
 * @param {{ id: string|number }[]} updates
 */
function gssdb_needsAllForUpdates_(table, records, updates) {
  if (!table.picks_.by.size || table.isLoaded_()) return false;
  const ids = new Set(records.map((r) => String(r.id)));
  return updates.some((u) => !ids.has(String(u.id)));
}

/**
 * 読んだレコードの行を、いくつかの表からまとめて削除する（論理削除。行は消さず、削除の列を true にする）。
 * versioned の表は版も 1 上げ（消す前に読んだ版で更新しようとしても、版が違うので書けない）、定義の onDelete が返した列も書く。
 * いくつの表でも Sheets API の呼び出しは 1 回（spreadsheets.batchUpdate）なので、途中で失敗して一部の表だけ消えることが無い。
 * ロックの中で、レコードを読み直した直後に呼ぶこと（読んだ行番号と版で書くため。版は比べない）。
 * 区画の表は、レコードの区画の列の値で区画を決める（読むだけの区画の行は GssdbError）。
 * @param {{ table: GssdbAnyTable, records: GssdbRecord[] }[]} targets 同じスプレッドシートの表と、その表で読んだレコード
 * @param {string} [user] onDelete に渡す
 * @param {{ now?: Date }} [options] now: onDelete に渡す時刻
 */
function gssdbDeleteRecords_(targets, user, { now = new Date() } = {}) {
  /** @type {{ table: GssdbTable, records: GssdbRecord[] }[]} */
  const used = targets.filter(({ records }) => records.length).flatMap(({ table, records }) =>
    (table instanceof GssdbPartitionedTable ? table.deleteTargets_(records) : [{ table, records }]));
  if (!used.length) return;
  /** @type {any[]} */
  const requests = [];
  for (const { table, records } of used) {
    const layout = table.layout_();
    const sheetId = table.sheet_().getSheetId();
    for (const r of records) {
      if (!Number.isInteger(r._row) || r._row < 2) {
        throw new Error(`gssdbDeleteRecords_: 表「${table.def.sheetName}」のレコードに行番号がありません（読んだレコードを渡してください）。`);
      }
      if (!table.def.versioned) {
        requests.push(gssdb_cellRequest_(sheetId, layout, r._row, GSSDB_DELETED_KEY, true));
        continue;
      }
      if (!Number.isInteger(r.version)) {
        throw new Error(`gssdbDeleteRecords_: 表「${table.def.sheetName}」のレコードに版がありません（readAll などで読んだレコードを渡してください）。`);
      }
      requests.push(...gssdb_changeCellRequests_(table, sheetId, layout, r._row, table.deleteChanges_(r, user, now)));
    }
  }
  gssdb_batchUpdate_("gssdbDeleteRecords_", used.map(({ table }) => table), used.map(({ table }) => table.spreadsheetId_()), requests);
  for (const { table, records } of used) {
    if (gssdb_isCachedTable_(table)) gssdb_removeCache_([table]);
    table.forgetLoaded_(records);
  }
}

/**
 * spreadsheets.batchUpdate を 1 回呼ぶ。1 回のリクエストは 1 つのスプレッドシートにしか書けないので、違えば Error
 * @param {string} caller エラーのメッセージに出す名前
 * @param {GssdbSheetSource[]} tables 書く表・採番の記録（シートがあるかを確かめる）
 * @param {string[]} spreadsheetIds 書く表のスプレッドシートの ID
 * @param {any[]} requests
 */
function gssdb_batchUpdate_(caller, tables, spreadsheetIds, requests) {
  const spreadsheetId = gssdb_oneSpreadsheetId_(caller, spreadsheetIds);
  gssdb_callSheetsApi_(tables, () => Sheets.Spreadsheets.batchUpdate({ requests }, spreadsheetId));
}

/**
 * 書くスプレッドシートの ID（1 つだけ。違うものが混ざっていれば Error）
 * @param {string} caller エラーのメッセージに出す名前
 * @param {string[]} spreadsheetIds
 * @return {string}
 */
function gssdb_oneSpreadsheetId_(caller, spreadsheetIds) {
  const ids = [...new Set(spreadsheetIds)];
  if (ids.length > 1) {
    throw new Error(`${caller}: 違うスプレッドシートにまたがって書けません（1 回の書き込みは 1 つのスプレッドシートだけ）。`);
  }
  return ids[0];
}

/**
 * 1 行の定義の列を書く updateCells のリクエスト（定義の列が続いている範囲ごと。間に人が足した列には触らない）
 * @param {GssdbTable} table
 * @param {number} sheetId
 * @param {{ [key: string]: any }} layout
 * @param {number} rowNo シートの行番号
 * @param {any[]} row 書く行（table.toRow_ の結果）
 * @return {any[]}
 */
function gssdb_updateCellsRequests_(table, sheetId, layout, rowNo, row) {
  return gssdb_definedColumnRuns_(table, layout).map(([from, to]) => ({ updateCells: {
    range: { sheetId, startRowIndex: rowNo - 1, endRowIndex: rowNo, startColumnIndex: from, endColumnIndex: to + 1 },
    rows: [{ values: row.slice(from, to + 1).map(gssdb_toCellData_) }],
    fields: "userEnteredValue",
  } }));
}

/**
 * 1 つのセルを書く updateCells のリクエスト
 * @param {number} sheetId
 * @param {{ [key: string]: any }} layout
 * @param {number} rowNo シートの行番号
 * @param {string} key 列の key
 * @param {any} value Sheets API で書く値（boolean・数値・文字）
 */
function gssdb_cellRequest_(sheetId, layout, rowNo, key, value) {
  return { updateCells: {
    range: { sheetId, startRowIndex: rowNo - 1, endRowIndex: rowNo, startColumnIndex: layout[key], endColumnIndex: layout[key] + 1 },
    rows: [{ values: [gssdb_toCellData_(value)] }],
    fields: "userEnteredValue",
  } };
}

/**
 * 1 行の、changes の列のセルだけを書く updateCells のリクエスト（列ごとに 1 つ）
 * @param {GssdbTable} table
 * @param {number} sheetId
 * @param {{ [key: string]: any }} layout
 * @param {number} rowNo シートの行番号
 * @param {{ [key: string]: any }} changes 列の key → レコードの値（定義の列だけ）
 * @return {any[]}
 */
function gssdb_changeCellRequests_(table, sheetId, layout, rowNo, changes) {
  return Object.entries(changes).map(([key, value]) => {
    const col = table.columns_.find((c) => c.key === key);
    return gssdb_cellRequest_(sheetId, layout, rowNo, key, gssdb_toCell_(col, value));
  });
}

/**
 * 値のある最後の行の次に行を足す appendCells のリクエスト
 * @param {number} sheetId
 * @param {any[][]} rows 書く行（table.toRow_ の結果）
 */
function gssdb_appendCellsRequest_(sheetId, rows) {
  return { appendCells: { sheetId, rows: rows.map((row) => ({ values: row.map(gssdb_toCellData_) })), fields: "userEnteredValue" } };
}

/**
 * 定義の列が続いている範囲（0 始まりの [最初, 最後] の組）。間に人が足した列があれば、そこで分ける
 * @param {GssdbTable} table
 * @param {{ [key: string]: any }} layout
 * @return {[number, number][]}
 */
function gssdb_definedColumnRuns_(table, layout) {
  const indexes = [...new Set(table.columns_.map((c) => layout[c.key]))].sort((a, b) => a - b);
  /** @type {[number, number][]} */
  const runs = [];
  for (const i of indexes) {
    const last = runs[runs.length - 1];
    if (last && last[1] === i - 1) last[1] = i; else runs.push([i, i]);
  }
  return runs;
}
