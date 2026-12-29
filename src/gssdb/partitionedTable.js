/**
 * 区画の表。1 つの論理表を、区画のキー（例: 日付の列の年）ごとのシート（「表の名前_キー」）に分ける。場所は目録で引く（catalog.js）。
 * gssdbOpen_ が、定義に partition がある表をこれで開く。公開メソッドは GssdbTable と同じ（使う側のコードは、表の形によらず同じ）。
 * 区画ごとの読み書きは、区画ごとの GssdbTable（sheetName が区画のシート名の定義）に任せる。
 *
 * - versioned の表だけ（ID で行を確かめるため）。キャッシュはしない。
 * - 区画の列が空の行は書けない（boolean の列は、空を false とする）。key は列の値 → 区画のキー（空でない文字列）。
 * - 読むとき: readRange の区画の列は、キーが key(from)〜key(to) の区画だけを読む（key が値の並びを保つときだけ正しい。守るのは使う側）。
 *   readBy の区画の列は、キーが key(value) の区画だけを読む（値の並びに頼らない）。ほかの列は、合う行だけを読む（readBy.js）。
 *   ほかの読み方は全部の区画を読む。同じスプレッドシートの区画は 1 回で読む。読むときは区画を作らない。
 * - 書くとき: 区画が目録に無ければ、スクリプトのロックの中で作る（目録を読み直す → シートを作る → 目録に足す）。
 *   「読むだけ」の区画には書けない（GssdbError）。違うスプレッドシートにまたがる書き込みは Error。
 * - 区画のキーを変える更新は、1 回の spreadsheets.batchUpdate で、前の区画の行を論理削除（削除の列と版 +1 だけ）にし、
 *   新しい区画に同じ ID の行（変更・版 +1・onUpdate の値を重ねたもの）を足す。同じ ID が 2 行になるので、ID で探す処理は削除でない行を選ぶ。
 * - update・updateMany・deleteById は、spreadsheets.batchUpdate の updateCells で書く（定義の列だけ。間に人が足した列には触らない）。
 * - _row は、その行がある区画のシートの行番号（場所の手がかり）。区画を移った行には入らない。
 *   _partition は、その行がある区画のキー。update などの partitionHint に渡すと、rowHint の行をその区画だけで読む。
 * - 定義に indexes もある表は、区画ごとの GssdbTable が、その区画の索引を持つ（索引のシートは、区画のあるスプレッドシートのもの）。
 *   区画がいくつあっても、索引で 1 回・行で 1 回で読む（案内がキャッシュに無ければ、もう 1 回）。
 *   区画を移る更新・削除では、索引を書かない（移った行は、行き先の区画の「まだ索引に無い行」になる。前の区画の項目は、読むときに外す）。
 * 末尾が _ のメソッドは、フレームワークの中だけで使う。
 */
class GssdbPartitionedTable {
  /**
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet 本体のスプレッドシート（目録と、新しく作る区画を置く）
   * @param {GssdbTableDef} def
   * @param {GssdbDef} dbDef
   * @param {GssdbCatalog} catalog gssdbOpen_ の結果の中で共有する目録
   */
  constructor(spreadsheet, def, dbDef, catalog) {
    /** 表の定義（読むだけ） */
    this.def = def;
    this.spreadsheet_ = spreadsheet;
    this.dbDef_ = dbDef;
    this.catalog_ = catalog;
    const partition = def.partition;
    if (!def.versioned) {
      throw new Error(`表「${def.sheetName}」: 区画（partition）は versioned の表だけに使えます。`);
    }
    if (def.cached) {
      throw new Error(`表「${def.sheetName}」: 区画の表はキャッシュできません（cached を外してください）。`);
    }
    if (!partition || typeof partition.key !== "function") {
      throw new Error(`表「${def.sheetName}」: partition.key には、列の値から区画のキー（文字列）を返す関数を書いてください。`);
    }
    /** 区画の形の手本（列の定義を確かめ、列の型を引くのに使う。シートは読まない） */
    this.template_ = new GssdbTable(spreadsheet, this.leafDef_(def.sheetName), dbDef);
    /** 区画の表の列（readRange の確かめに使う） */
    this.columns_ = this.template_.columns_;
    /** 索引の列（GssdbTable と同じ） */
    this.indexes_ = this.template_.indexes_;
    const col = this.columns_.find((c) => c.key === partition.column);
    if (!col) {
      throw new Error(`表「${def.sheetName}」: 区画の列「${partition.column}」がありません。`);
    }
    // 削除では区画を移らず、削除の行は読み込みにも出てこないので、「消した行の区画」にはならない
    if (col.key === GSSDB_DELETED_KEY) {
      throw new Error(`表「${def.sheetName}」: 削除の列（${GSSDB_DELETED_KEY}）は区画の列に使えません。`);
    }
    this.partitionColumn_ = col;
    /** @type {GssdbSequence|null} 連番の採番の記録（全部の区画で 1 つ。連番の表だけ） */
    this.sequence_ = this.template_.sequence_;
    /** @type {Map<string, GssdbTable>} 区画のキー → 区画の表（この実行の中で使い回す） */
    this.leaves_ = new Map();
    /** @type {GssdbPicks} preload の行の指定・readBy で読んだ、一部の行（全部の区画で 1 つ。どの区画に書いても捨てる） */
    this.picks_ = gssdb_newPicks_();
  }

  /**
   * すべての行（全部の区画。読んでいない区画を、同じスプレッドシートなら 1 回で読む）
   * @return {GssdbRecord[]}
   */
  readAll() {
    gssdbLoad_([this]);
    return this.parts_().flatMap((p) => p.leaf.records_).map((r) => ({ ...r }));
  }

  /**
   * ID の行（無ければ null）。全部の区画を読む（大きな表では readRange で範囲を絞ってから探す）。
   * 索引もある表は、全部の区画の索引で、その行だけを読む（locate_）。
   * preload の行の指定で読んだ行は、読み直さずに返す（この表に書くまで）
   * @param {string|number} id
   * @return {GssdbRecord|null}
   */
  get(id) {
    if (!this.isLoaded_() && this.picks_.rows.has(String(id))) {
      const picked = this.picks_.rows.get(String(id));
      return picked ? { ...picked } : null;
    }
    if (!this.template_.canFindById_()) {
      gssdbLoad_([this]);
    }
    for (const p of this.parts_()) {
      const found = p.leaf.known_(id);
      if (found) return { ...found };
    }
    if (this.isLoaded_()) return null;
    const [record] = this.findRecords_([{ id }]);
    return record ? { ...record } : null;
  }

  /**
   * column の値が from 以上・to 未満の行（GssdbTable.readRange と同じ結果・同じ順）。
   * column が区画の列なら、キーが key(from)〜key(to) の区画だけを読む（to の区画も読む）。そうでなければ全部の区画を読む。
   * 読む区画と preload の表は、同じスプレッドシートなら 1 回で読む（目録を読んでいなければ、その前に 1 回）。
   * column に索引があり、from・to のどちらかがあれば、読む区画のそれぞれを索引で読む（gssdb_rangeRecords_。
   * 索引が合わない区画があれば、その区画だけ全部を読む 1 回が増える）。
   * @param {string} column 列の key
   * @param {{ from?: any, to?: any, preload?: GssdbAnyTable[] }} [options]
   * @return {GssdbRecord[]}
   */
  readRange(column, { from, to, preload = [] } = {}) {
    gssdb_assertRangeColumn_(this, column);
    gssdb_assertPreloadTables_(preload);
    const hasFrom = from !== undefined && from !== null;
    let parts = this.parts_();
    if (column === this.def.partition.column) {
      const low = hasFrom ? this.def.partition.key(from) : null;
      const high = to !== undefined && to !== null ? this.def.partition.key(to) : null;
      parts = parts.filter((p) => (low === null || p.entry.key >= low) && (high === null || p.entry.key <= high));
    }
    return gssdb_pickRange_(gssdb_rangeRecords_(parts.map((p) => p.leaf), column, from, to, preload), column, from, to);
  }

  /**
   * 列の値が同じ行（GssdbTable.readBy と同じ引数・結果。順は区画のキーの順・区画の中はシートの行の順）。
   * 条件に区画の列があれば、キーが key(値) の区画だけを読む（区画が無ければ空。作らない）。そうでなければ全部の区画から探す。
   * 条件の列のどれかに索引があれば、索引で読む。無ければ、条件が区画の列だけなら、その区画の全部を読み（1 回）、
   * ほかの列の条件もあれば、その中の合う行だけを読む（readBy.js）。
   * @param {string | { [key: string]: any }} column 列の key か、列の key → 値
   * @param {any} [value] 列の値と同じ種類の値。空（null・undefined・""）は Error
   * @return {GssdbRecord[]}
   */
  readBy(column, value) {
    return gssdb_readBy_(this, column, value);
  }

  /**
   * いくつかの列だけを読む（全部の区画。見出しを読んでいなければ 1 回、列を 1 回。同じスプレッドシートなら）。
   * _row は、その行がある区画の行番号。使い回さない
   * @param {string[]} keys
   * @return {GssdbRecord[]}
   */
  readColumns(keys) {
    const parts = this.parts_();
    if (parts.every((p) => p.leaf.isLoaded_())) {
      return parts.flatMap((p) => p.leaf.readColumns(keys));
    }
    gssdb_loadHeaders_(parts.map((p) => p.leaf));
    const plans = parts.map((p) => p.leaf.columnRanges_(keys));
    const got = gssdb_batchGetMany_(parts.map((p, i) => ({ table: p.leaf, ranges: plans[i].ranges })));
    return parts.flatMap((p, i) => p.leaf.recordsFromColumns_(plans[i].columns, got[i]));
  }

  /**
   * 区画の表はキャッシュしないので、読み直さない
   * @return {boolean} いつも false
   */
  reloadIfCached() {
    return false;
  }

  /**
   * 行を、区画ごとに末尾に追加する（区画が無ければ作る）。区画ごとに append を 1 回呼ぶ
   * （区画が複数なら、途中で失敗すると一部の区画だけ書かれる）。見出しは、読んでいない区画の分を 1 回でまとめて読む。
   * @param {{ [key: string]: any }[]} records
   * @param {string} [user]
   * @return {GssdbRecord[]} 追加したレコード（records と同じ順。_row は区画の行番号）
   */
  insertMany(records, user) {
    if (!records.length) {
      return [];
    }
    gssdb_assertNotDeleted_(this, records);
    return this.sequence_ ? gssdbWithScriptLock_(() => this.insertRows_(records, user)) : this.insertRows_(records, user);
  }

  /**
   * 連番を count 個、先に取る（GssdbTable.reserveIds と同じ。番号は全部の区画で 1 つ）
   * @param {number} count
   * @return {number[]}
   */
  reserveIds(count) {
    return this.template_.reserveIds(count);
  }

  /**
   * insertMany の中身（連番の表は、スクリプトのロックの中で呼び、行を書く前に番号を進める）
   * @param {{ [key: string]: any }[]} source
   * @param {string} [user]
   * @return {GssdbRecord[]}
   */
  insertRows_(source, user) {
    const groups = this.groupByPartition_(source);
    const parts = [...groups.keys()].map((key) => this.writablePart_(key));
    const records = this.issueIds_(source, gssdb_loadHeaders_(parts.map((p) => p.leaf), { sequence: this.sequence_, withState: true }), "insertMany");
    /** @type {GssdbRecord[]} */
    const out = new Array(records.length);
    for (const p of parts) {
      const indexes = groups.get(p.entry.key);
      const inserted = p.leaf.insertMany(indexes.map((i) => records[i]), user);
      indexes.forEach((i, k) => { out[i] = inserted[k]; });
    }
    return out;
  }

  /**
   * ID の行の一部の項目を更新する（GssdbTable.update と同じ引数・結果）。区画の列を別のキーの値にすると、その区画へ移る
   * （返すレコードに _row は入らない）。
   * rowHint があれば、全部の区画の見出し（読んでいないもの）と、rowHint の行と preload の表を 1 回で読み、ID が合う区画を使う。
   * rowHint の行は、partitionHint（読んだレコードの _partition）があればその区画だけ、無ければ全部の区画で読む
   * （無いと、ほかの区画のシートの行数より大きい rowHint では読めず、ID 列から探す）。
   * 外れたら、全部の区画の ID 列から探す（索引もある表は、その前に索引で探す）。書き込みは spreadsheets.batchUpdate 1 回。
   * 索引の列の値を変えるときは、GssdbTable.update と同じく、中で全員共通のスクリプトのロックを取る。
   * @param {string|number} id
   * @param {{ [key: string]: any } | ((current: GssdbRecord) => { [key: string]: any })} changes
   * @param {{ expectedVersion?: number, user?: string, rowHint?: number, partitionHint?: string, preload?: GssdbPreload[],
   *   guard?: (current: GssdbRecord) => void }} [options]
   * @return {{ ok: true, record: GssdbRecord, conflict?: undefined } | { ok: false, conflict: true, record: GssdbRecord }}
   */
  update(id, changes, options = {}) {
    return gssdb_withIndexLock_([{ table: this, changes: [changes] }], () => this.updateRow_(id, changes, options));
  }

  /**
   * update の中身
   * @param {string|number} id
   * @param {any} changes
   * @param {{ expectedVersion?: number, user?: string, rowHint?: number, partitionHint?: string, preload?: GssdbPreload[],
   *   guard?: (current: GssdbRecord) => void }} options
   * @return {{ ok: true, record: GssdbRecord, conflict?: undefined } | { ok: false, conflict: true, record: GssdbRecord }}
   */
  updateRow_(id, changes, { expectedVersion, user, rowHint, partitionHint, preload = [], guard }) {
    const [found] = this.locate_([{ id, rowHint, partitionHint }], preload);
    if (!found) {
      throw new GssdbError("対象の行が見つかりません（削除されたか、ID が変わりました）。再読み込みしてください。");
    }
    if (guard) {
      gssdb_loadMissing_(preload);
      guard({ ...found.current });
    }
    if (expectedVersion !== undefined && expectedVersion !== null && found.current.version !== expectedVersion) {
      return { ok: false, conflict: true, record: found.current };
    }
    const next = found.part.leaf.nextRecord_(found.current,
      typeof changes === "function" ? changes({ ...found.current }) : changes, user, found.part.leaf.layout_());
    const plan = this.planRow_(found, next);
    this.writeRowPlans_("update", [plan]);
    return { ok: true, record: { ...plan.record } };
  }

  /**
   * 複数の行の一部の項目を、まとめて更新する（GssdbTable.updateMany と同じ引数・結果）。区画を移る行があってもよい。
   * 読み込みは update と同じ（rowHint が合えば 1 回）、書き込みは spreadsheets.batchUpdate 1 回。
   * @param {{ id: string|number, changes: { [key: string]: any } | ((current: GssdbRecord) => { [key: string]: any }),
   *           expectedVersion?: number, rowHint?: number, partitionHint?: string }[]} updates
   * @param {string} [user]
   * @param {{ preload?: GssdbPreload[], guard?: (current: GssdbRecord) => string }} [options]
   * @return {({ ok: true, record: GssdbRecord } | { ok: false, conflict: true, record: GssdbRecord } | { ok: false, notFound: true }
   *   | { ok: false, rejected: string, record: GssdbRecord })[]}
   */
  updateMany(updates, user, { preload = [], guard } = {}) {
    if (new Set(updates.map((u) => String(u.id))).size !== updates.length) {
      throw new Error("updateMany: 同じ ID が複数あります（1 つにまとめて渡してください）。");
    }
    if (!updates.length) {
      return [];
    }
    return gssdb_withIndexLock_([{ table: this, changes: updates.map((u) => u.changes) }], () => this.updateRows_(updates, user, preload, guard));
  }

  /**
   * updateMany の中身
   * @param {{ id: string|number, changes: any, expectedVersion?: number, rowHint?: number, partitionHint?: string }[]} updates
   * @param {string|undefined} user
   * @param {GssdbPreload[]} preload
   * @param {((current: GssdbRecord) => string)|undefined} guard
   * @return {any[]}
   */
  updateRows_(updates, user, preload, guard) {
    const located = this.locate_(updates.map((u) => ({ id: u.id, rowHint: u.rowHint, partitionHint: u.partitionHint })), preload);
    if (guard) {
      gssdb_loadMissing_(preload);
    }
    /** @type {any[]} */
    const results = [];
    /** @type {GssdbRowPlan[]} */
    const plans = [];
    updates.forEach((u, i) => {
      const found = located[i];
      if (!found) {
        results.push({ ok: false, notFound: true });
        return;
      }
      const rejected = guard ? guard({ ...found.current }) : "";
      if (rejected) {
        results.push({ ok: false, rejected, record: found.current });
        return;
      }
      if (u.expectedVersion !== undefined && u.expectedVersion !== null && found.current.version !== u.expectedVersion) {
        results.push({ ok: false, conflict: true, record: found.current });
        return;
      }
      const changes = typeof u.changes === "function" ? u.changes({ ...found.current }) : u.changes;
      const plan = this.planRow_(found, found.part.leaf.nextRecord_(found.current, changes, user, found.part.leaf.layout_()));
      plans.push(plan);
      results.push({ ok: true, record: plan.record });
    });
    if (plans.length) {
      this.writeRowPlans_("updateMany", plans);
    }
    return results.map((r) => ("record" in r ? { ...r, record: { ...r.record } } : r));
  }

  /**
   * 区画の表は versioned なので使えない（update を使う）
   * @param {{ row: number, changes: { [key: string]: any } }[]} updates
   */
  updateMasterRows(updates) {
    throw new Error(`表「${this.def.sheetName}」は updateMasterRows できません（update を使う）。`);
  }

  /**
   * ID の行を削除する（論理削除。GssdbTable.deleteById と同じ引数・結果）。削除の列を true にし、版を 1 上げ、onDelete の値を重ねる。
   * 読み込みは update と同じ、書き込みは spreadsheets.batchUpdate 1 回。
   * @param {string|number} id
   * @param {{ expectedVersion?: number, user?: string, rowHint?: number, partitionHint?: string, preload?: GssdbPreload[],
   *   guard?: (current: GssdbRecord) => void }} [options]
   * @return {{ ok: true, record: GssdbRecord, conflict?: undefined } | { ok: false, conflict: true, record: GssdbRecord }}
   */
  deleteById(id, { expectedVersion, user, rowHint, partitionHint, preload = [], guard } = {}) {
    const [found] = this.locate_([{ id, rowHint, partitionHint }], preload);
    if (!found) {
      throw new GssdbError("対象の行が見つかりません（すでに削除されたか、ID が変わりました）。再読み込みしてください。");
    }
    if (guard) {
      gssdb_loadMissing_(preload);
      guard({ ...found.current });
    }
    if (expectedVersion !== undefined && expectedVersion !== null && found.current.version !== expectedVersion) {
      return { ok: false, conflict: true, record: found.current };
    }
    this.assertWritable_(found.part);
    const { leaf } = found.part;
    const layout = leaf.layout_();
    const sheetId = leaf.sheet_().getSheetId();
    const changes = leaf.deleteChanges_(found.current, user, new Date());
    // 区画の無い表と同じく、書いて読み直したときの形（空は null、日時は秒まで）で返す
    const record = leaf.fromApiRow_(leaf.toRow_({ ...found.current, ...changes }, layout), layout, found.row);
    gssdb_batchUpdate_("deleteById", [leaf], [leaf.spreadsheetId_()], gssdb_changeCellRequests_(leaf, sheetId, layout, found.row, changes));
    leaf.forgetLoaded_([record]);
    return { ok: true, record: { ...record } };
  }

  /**
   * データの行をすべて書き換える（移行用。今の 1 つのシートから区画へ移すときなど）。行を区画に分け、区画ごとに
   * GssdbTable.replaceAll で書く（区画が無ければ作る。行が入らない区画は空にする）。区画ごとに clear と append を呼ぶので、
   * 全部書くか何も書かないかにはならない。「読むだけ」の区画があれば GssdbError（何もしない）。
   * @param {{ [key: string]: any }[]} records
   * @param {string} [user]
   */
  replaceAll(records, user) {
    if (this.sequence_ || this.indexes_.length) {
      gssdbWithScriptLock_(() => this.replaceRows_(records, user));
    } else {
      this.replaceRows_(records, user);
    }
  }

  /** この実行の中で読んだ内容（区画のレコード・列の位置・目録）を捨てる（キャッシュは消さない） */
  clearCache() {
    for (const leaf of this.leaves_.values()) leaf.clearCache();
    this.catalog_.entries = null;
    gssdb_clearPicks_(this.picks_);
  }

  // ---------- ここから下は、フレームワークの中だけで使う ----------

  /**
   * replaceAll の中身（連番の表は、スクリプトのロックの中で呼び、行を書く前に番号を進める）
   * @param {{ [key: string]: any }[]} source
   * @param {string} [user]
   */
  replaceRows_(source, user) {
    const readOnly = this.parts_().find((p) => p.entry.readOnly);
    if (readOnly) {
      throw new GssdbError(`区画「${readOnly.entry.sheetName}」は読むだけなので、表「${this.def.sheetName}」を replaceAll できません。`);
    }
    const groups = this.groupByPartition_(source);
    for (const key of groups.keys()) {
      this.writablePart_(key);
    }
    const parts = this.parts_();
    const values = gssdb_loadHeaders_(parts.map((p) => p.leaf), { sequence: this.sequence_ });
    const records = this.issueIds_(source, values, "replaceAll", { adopt: true });
    for (const p of parts) {
      p.leaf.replaceAll((groups.get(p.entry.key) || []).map((i) => records[i]), user);
    }
  }

  /**
   * 足す行に ID を付け、連番なら番号を進める（区画が別のスプレッドシートにあってもよいよう、行とは別の 1 回で書く）
   * @param {{ [key: string]: any }[]} records
   * @param {any[][]|null} sequenceValues 採番の記録のシートの値（連番の表だけ）
   * @param {string} caller エラーのメッセージに出す名前
   * @param {{ adopt?: boolean }} [options] GssdbSequence.assign_ と同じ
   * @return {{ [key: string]: any }[]}
   */
  issueIds_(records, sequenceValues, caller, options) {
    const { rows, request } = this.template_.issueIds_(records, sequenceValues, options);
    if (request) {
      gssdb_batchUpdate_(caller, [this.sequence_], [this.sequence_.spreadsheetId_()], [request]);
    }
    return rows;
  }

  /** この実行の中で、目録と全部の区画を読んだか（目録を読んでいなければ false。読まない） */
  isLoaded_() {
    return !!this.catalog_.entries && this.parts_().every((p) => p.leaf.isLoaded_());
  }

  /**
   * 目録にある全部の区画の表（目録を読んでいなければ読む）
   * @return {GssdbTable[]}
   */
  allLeaves_() {
    return this.parts_().map((p) => p.leaf);
  }

  /**
   * readBy・gssdbLoad_ の条件で読む区画の表（条件に区画の列があれば、その値の区画だけ。無ければ空）
   * @param {GssdbCondition[]} conditions
   * @return {GssdbTable[]}
   */
  leavesBy_(conditions) {
    const own = conditions.find((c) => c.key === this.def.partition.column);
    if (!own) return this.allLeaves_();
    const keys = new Set(own.values.map((value) => this.partitionKeyOf_(value)));
    return this.parts_().filter((p) => keys.has(p.entry.key)).map((p) => p.leaf);
  }

  /**
   * 目録にある、この表の区画（キーの順）
   * @return {GssdbPart[]}
   */
  parts_() {
    return gssdb_loadCatalog_(this.catalog_)
      .filter((e) => e.table === this.def.sheetName)
      .sort((a, b) => (a.key < b.key ? -1 : a.key > b.key ? 1 : 0))
      .map((entry) => ({ entry, leaf: this.leafOf_(entry) }));
  }

  /**
   * 目録の行の区画の表（この実行の中で使い回す）
   * @param {GssdbCatalogEntry} entry
   * @return {GssdbTable}
   */
  leafOf_(entry) {
    let leaf = this.leaves_.get(entry.key);
    if (!leaf || leaf.def.sheetName !== entry.sheetName || leaf.spreadsheetId_() !== entry.spreadsheetId) {
      leaf = this.newLeaf_(gssdb_catalogSpreadsheet_(this.catalog_, entry.spreadsheetId), entry.sheetName, entry.key);
      this.leaves_.set(entry.key, leaf);
    }
    return leaf;
  }

  /**
   * 区画ごとの表
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
   * @param {string} sheetName
   * @param {string} key 区画のキー
   * @return {GssdbTable}
   */
  newLeaf_(spreadsheet, sheetName, key) {
    const leaf = new GssdbTable(spreadsheet, this.leafDef_(sheetName), this.dbDef_);
    leaf.partitionKey_ = key;
    leaf.picks_ = this.picks_;
    leaf.sequence_ = null;   // 番号は全部の区画で 1 つなので、区画の表が付ける
    return leaf;
  }

  /**
   * 区画の表の定義（partition を除き、sheetName を区画のシート名にしたもの）
   * @param {string} sheetName
   * @return {GssdbTableDef}
   */
  leafDef_(sheetName) {
    const { partition, ...rest } = this.def;
    return { ...rest, sheetName };
  }

  /**
   * 区画の列の値 → 区画のキー。値が空・key が空でない文字列を返さなければ Error。
   * boolean の列は、セルに書く値（空は false）にしてから key に渡す（書いて読み直した値と、区画がずれないように）
   * @param {any} value
   * @return {string}
   */
  partitionKeyOf_(value) {
    if (this.partitionColumn_.base === "boolean") {
      value = gssdb_toCell_(this.partitionColumn_, value);
    }
    if (value === null || value === undefined || value === "") {
      throw new Error(`表「${this.def.sheetName}」: 区画の列「${this.partitionColumn_.name}」が空の行は書けません。`);
    }
    const key = this.def.partition.key(value);
    if (typeof key !== "string" || key === "") {
      throw new Error(`表「${this.def.sheetName}」: partition.key が区画のキー（空でない文字列）を返しませんでした（値: ${value}）。`);
    }
    return key;
  }

  /**
   * 行を区画のキーで分ける（キー → records の番号。records の順）
   * @param {{ [key: string]: any }[]} records
   * @return {Map<string, number[]>}
   */
  groupByPartition_(records) {
    /** @type {Map<string, number[]>} */
    const groups = new Map();
    records.forEach((r, i) => {
      const key = this.partitionKeyOf_(r[this.def.partition.column]);
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(i);
    });
    return groups;
  }

  /**
   * 書く区画（目録に無ければ作る）。「読むだけ」なら GssdbError
   * @param {string} key
   * @return {GssdbPart}
   */
  writablePart_(key) {
    let part = this.parts_().find((p) => p.entry.key === key);
    if (!part) {
      this.createPartition_(key);
      part = this.parts_().find((p) => p.entry.key === key);
    }
    this.assertWritable_(part);
    return part;
  }

  /**
   * @param {GssdbPart} part
   */
  assertWritable_(part) {
    if (part.entry.readOnly) {
      throw new GssdbError(`区画「${part.entry.sheetName}」は読むだけです（書けません）。`);
    }
  }

  /**
   * 区画を作る（本体のスプレッドシートに）。年に 1 回ほどなので、全員共通のスクリプトのロックの中で行う
   * （使う側のロックの中から呼んでよい。gssdbWithScriptLock_ は入れ子にできる）。
   * 目録をシートから読み直す → 無ければシートを作る（見出し・日付の表示形式・固定行）→ 索引もある表なら、空の索引を作る →
   * 目録の行を足す → 目録のキャッシュを消す。
   * シートを作ったあとに失敗しても、やり直すと、あるシートをそのまま使って目録に足す。
   * @param {string} key
   */
  createPartition_(key) {
    gssdbWithScriptLock_(() => {
      gssdb_loadCatalog_(this.catalog_, { noCache: true });
      if (this.catalog_.entries.some((e) => e.table === this.def.sheetName && e.key === key)) {
        return;   // ほかの人が先に作った
      }
      const sheetName = `${this.def.sheetName}_${key}`;
      const leaf = this.newLeaf_(this.spreadsheet_, sheetName, key);
      if (leaf.indexes_.length) leaf.indexSheet_();   // 無ければ、シートを作る前に止まる
      leaf.ensureSheet_();
      if (leaf.indexes_.length) {
        gssdb_dropIndex_(leaf);   // 前に途中で失敗していれば、その分が残っている
        gssdb_buildIndex_(leaf);
      }
      gssdb_appendCatalogEntry_(this.catalog_, { table: this.def.sheetName, key, spreadsheetId: this.spreadsheet_.getId(), sheetName });
      this.leaves_.set(key, leaf);
    });
  }

  /**
   * ID の行を、区画の全体を読まずに探して読む（locate_。見つからなければ null）
   * @param {{ id: string|number, partitionHint?: string }[]} items 同じ ID は 1 つだけ
   * @return {(GssdbRecord|null)[]} items と同じ順
   */
  findRecords_(items) {
    return this.locate_(items, []).map((found) => (found ? found.current : null));
  }

  /**
   * ID の行を、全部の区画から探して読む（update・updateMany・deleteById）。削除の行は選ばない。
   * - rowHint があれば: 全部の区画の見出し（読んでいないもの）と、rowHint の行と preload の表を 1 回で読み、
   *   ID が合う区画を使う（キーの順で最初の区画）。rowHint の行は、partitionHint があればその区画だけ、無ければ全部の区画で読む。
   *   どれかの区画のシートの行数より大きい rowHint があれば、その 1 回は失敗するので、当たらなかったものとする。
   * - 当たらず、索引もある表なら: 区画ごとの ID の索引で探す（gssdb_findByIds_。partitionHint があればその区画だけ）。削除の行だけが見つかったときは、ほかの区画に移っていることがあるので、次に進む。
   * - 当たらなければ: 見出しを読み（読んでいなければ 1 回）、全部の区画の ID 列と削除の列を 1 回で読んで探し、その行を 1 回で読む。
   * @param {{ id: string|number, rowHint?: number, partitionHint?: string }[]} items
   * @param {GssdbPreload[]} preload
   * @return {(GssdbFound|null)[]} items と同じ順（見つからなければ null）
   */
  locate_(items, preload) {
    const parts = this.parts_();
    /** @type {(GssdbFound|null)[]} */
    const found = items.map(() => null);
    const hints = items.map((it) => (Number.isInteger(it.rowHint) && it.rowHint >= 2 ? it.rowHint : null));
    const hinted = items.map((it) => (it.partitionHint === undefined || it.partitionHint === null ? null : String(it.partitionHint)));
    /** その区画で読むか（rowHint があり、partitionHint が無いかその区画） */
    const reads = (/** @type {GssdbPart} */ p, /** @type {number} */ k) => hints[k] !== null && (hinted[k] === null || hinted[k] === p.entry.key);
    /** 区画ごとに、読む rowHint の行 */
    const rowsOf = parts.map((p) => [...new Set(items.flatMap((_, k) => (reads(p, k) ? [hints[k]] : [])))]);
    if (rowsOf.some((rows) => rows.length)) {
      const needHeader = parts.map((p) => !p.leaf.hasLayout_());
      let got = null;
      try {
        got = gssdb_batchGetMany_(parts.map((p, i) => ({ table: p.leaf,
          ranges: [...(needHeader[i] ? [p.leaf.rangeName_("1:1")] : []), ...rowsOf[i].map((r) => p.leaf.rangeName_(`${r}:${r}`))] })), preload);
      } catch (e) {
        // Sheets API は、シートの行数より下の範囲を 1 つでも含むと、リクエスト全体を失敗にする（下の、ID 列から探す方に進む）
        if (!gssdb_isGridLimitError_(e)) throw e;
      }
      if (got) {
        parts.forEach((p, i) => {
          if (needHeader[i]) p.leaf.loadHeader_(got[i][0][0] || []);
          const rows = got[i].slice(needHeader[i] ? 1 : 0);
          items.forEach((it, k) => {
            if (found[k] || !reads(p, k)) return;
            const cells = rows[rowsOf[i].indexOf(hints[k])][0] || [];
            if (p.leaf.isLiveRowOf_(cells, p.leaf.layout_(), it.id)) found[k] = this.found_(p, hints[k], cells);
          });
        });
      }
    }
    const unhit = items.map((_, k) => k).filter((k) => !found[k]);
    if (unhit.length && parts.length && this.template_.canFindById_()) {
      gssdb_findByIds_(unhit.map((k) => {
        const own = parts.filter((p) => p.entry.key === hinted[k]);
        return { id: items[k].id, tables: (own.length ? own : parts).map((p) => p.leaf) };
      }), preload).found.forEach((near, j) => {
        if (near && !near.deleted) found[unhit[j]] = this.found_(parts.find((p) => p.leaf === near.table), near.row, near.cells);
      });
    }
    const missing = unhit.filter((k) => !found[k]);
    if (missing.length && parts.length) {
      gssdb_loadHeaders_(parts.map((p) => p.leaf));
      const ids = missing.map((k) => items[k].id);
      const idGot = gssdb_batchGetMany_(parts.map((p) => ({ table: p.leaf, ranges: p.leaf.idColumnRanges_(p.leaf.layout_()) })));
      /** @type {({ part: GssdbPart, row: number }|null)[]} */
      const where = missing.map(() => null);
      parts.forEach((p, i) => {
        p.leaf.rowsFromIdColumns_(idGot[i], ids).forEach((row, j) => {
          if (row && !where[j]) where[j] = { part: p, row };
        });
      });
      const hits = missing.map((k, j) => ({ k, w: where[j] })).filter((x) => x.w);
      if (hits.length) {
        const got = gssdb_batchGetMany_(hits.map(({ w }) => ({ table: w.part.leaf, ranges: [w.part.leaf.rangeName_(`${w.row}:${w.row}`)] })), preload);
        hits.forEach(({ k, w }, j) => { found[k] = this.found_(w.part, w.row, got[j][0][0] || []); });
      }
    }
    return found;
  }

  /**
   * @param {GssdbPart} part
   * @param {number} row
   * @param {any[]} cells Sheets API で読んだ行
   * @return {GssdbFound}
   */
  found_(part, row, cells) {
    const layout = part.leaf.layout_();
    // 定義の列の間に人が足した列があっても消さないよう、元の値に重ねて書く
    const base = gssdb_padRow_(cells, layout._dataWidth).slice(0, layout._dataWidth);
    const current = part.leaf.fromApiRow_(base, layout, row);
    part.leaf.remember_(current);
    return { part, row, base, current };
  }

  /**
   * 読み直した行を next にする書き込み（spreadsheets.batchUpdate のリクエスト）を作る。
   * 区画のキーが変わらなければ、その行の定義の列を書く。変われば、前の区画の行の削除の列と版を書き、新しい区画（無ければ作る）に足す。
   * 削除の列を true にする更新は、区画を移らない。
   * @param {GssdbFound} found
   * @param {GssdbRecord} next
   * @return {GssdbRowPlan}
   */
  planRow_(found, next) {
    const { part, row, base, current } = found;
    this.assertWritable_(part);
    const leaf = part.leaf;
    const layout = leaf.layout_();
    const sheetId = leaf.sheet_().getSheetId();
    const key = next[GSSDB_DELETED_KEY] === true ? part.entry.key : this.partitionKeyOf_(next[this.def.partition.column]);
    if (key === part.entry.key) {
      const out = leaf.toRow_(next, layout, base);
      const record = leaf.fromApiRow_(out, layout, row);
      return { requests: gssdb_updateCellsRequests_(leaf, sheetId, layout, row, out), spreadsheetIds: [leaf.spreadsheetId_()], tables: [leaf],
        record, moves: gssdb_indexMoves_(leaf, current, record, row), done: () => leaf.settleLoaded_(record) };
    }
    const to = this.writablePart_(key);
    return this.planMove_(part, current, row, next, to);
  }

  /**
   * 区画を移る書き込み（前の区画の行を論理削除にし、新しい区画に同じ ID の行を足す）
   * @param {GssdbPart} from
   * @param {GssdbRecord} current 前の区画の行（読んだもの）
   * @param {number} row 前の区画の行番号
   * @param {GssdbRecord} next 書く行（nextRecord_ の結果）
   * @param {GssdbPart} to
   * @return {GssdbRowPlan}
   */
  planMove_(from, current, row, next, to) {
    const layout = from.leaf.layout_();
    const sheetId = from.leaf.sheet_().getSheetId();
    gssdb_loadHeaders_([to.leaf]);
    const toLayout = to.leaf.layout_();
    to.leaf.assertFirstHeader_(toLayout);
    const { _row, ...record } = to.leaf.fromApiRow_(to.leaf.toRow_({ ...next, [GSSDB_DELETED_KEY]: false }, toLayout), toLayout, undefined);
    return {
      requests: [
        // 前の区画の行は、削除の列と版だけを書く（消すのではなく移す更新なので onDelete は呼ばない。onUpdate の値は新しい区画の行に入る）
        gssdb_cellRequest_(sheetId, layout, row, GSSDB_DELETED_KEY, true),
        gssdb_cellRequest_(sheetId, layout, row, "version", next.version),
        gssdb_appendCellsRequest_(to.leaf.sheet_().getSheetId(), [to.leaf.toRow_(record, toLayout)]),
      ],
      spreadsheetIds: [from.leaf.spreadsheetId_(), to.leaf.spreadsheetId_()],
      tables: [from.leaf, to.leaf],
      record,
      moves: [],
      done: () => {
        from.leaf.forgetLoaded_([current]);
        to.leaf.records_ = null;
        to.leaf.lastRow_ = null;   // 足した行の行番号は応答で分からないので、次に使うときに読み直す
      },
    };
  }

  /**
   * 行と、索引に足す項目を、spreadsheets.batchUpdate 1 回で書き、手元の読んだ内容を直す（update・updateMany）
   * @param {string} caller エラーのメッセージに出す名前
   * @param {GssdbRowPlan[]} plans
   */
  writeRowPlans_(caller, plans) {
    const indexRequests = gssdb_moveRequests_(plans.flatMap((p) => p.moves));
    gssdb_batchUpdate_(caller, plans.flatMap((p) => p.tables), plans.flatMap((p) => p.spreadsheetIds),
      [...plans.flatMap((p) => p.requests), ...indexRequests]);
    plans.forEach((p) => p.done());
  }

  /**
   * gssdbWriteBatch_ のこの表の分を作る。版は、この実行の中で読んだ区画の内容と比べる（何も読んでいなければ全部の区画を読む）。
   * 索引のある表は、読んでいない行だけを、全部の区画の索引で読んで比べる（gssdb_readForBatch_）。
   * 索引の無い表で、一部の区画だけを読んでいれば（readRange・readBy）、その区画の行だけを更新できる。読んだ区画に無い行の更新は GssdbError（readBy で要る行だけを読んでいれば、全部の区画を読んで比べる）。区画を移る更新・足す行の区画が無ければ作る。
   * @param {{ [key: string]: any }[]} inserts
   * @param {{ id: string|number, changes: { [key: string]: any }, expectedVersion?: number }[]} updates
   * @param {string} user
   * @param {Date} now
   * @return {GssdbBatchPlan}
   */
  batchPlan_(inserts, updates, user, now) {
    const known = this.parts_().filter((p) => p.leaf.records_);
    if (this.indexes_.length) {
      gssdb_readForBatch_(this, this.allLeaves_(), inserts, updates);
    } else if (!known.length || gssdb_needsAllForUpdates_(this, known.flatMap((p) => p.leaf.records_), updates)) {
      gssdbLoad_([this]);
    }
    const loaded = this.parts_().filter((p) => p.leaf.records_ || p.leaf.seen_.size || p.leaf.deletedIds_.size);
    const allKnown = this.indexes_.length > 0 || this.parts_().every((p) => p.leaf.isLoaded_());
    /** @type {Map<string, { part: GssdbPart, record: GssdbRecord }>} */
    const byId = new Map();
    for (const part of loaded) {
      for (const record of part.leaf.records_ || part.leaf.seen_.values()) byId.set(String(record.id), { part, record });
    }
    for (const u of updates) {
      const hit = byId.get(String(u.id));
      if (!hit) {
        throw new GssdbError(allKnown
          ? "対象の行が見つかりません（ID が変わりました）。再読み込みしてください。"
          : "対象の行が、読んだ範囲にありません（削除されたか、読んでいない範囲の行です）。その行を含む範囲を readRange で読んでください（区画の列の値が分かれば readBy でもよい）。");
      }
      if (u.expectedVersion !== undefined && u.expectedVersion !== null && hit.record.version !== u.expectedVersion) {
        return { ok: false, conflict: true, record: hit.record };
      }
    }
    gssdb_assertNotDeleted_(this, inserts);
    for (const r of inserts) {
      if (byId.has(String(r.id)) || loaded.some((p) => p.leaf.deletedIds_.has(String(r.id)))) {
        throw new Error(`gssdbWriteBatch_: ID「${r.id}」はすでにあります。`);
      }
    }
    /** @type {GssdbRowPlan[]} */
    const rowPlans = updates.map((u) => {
      const { part, record } = byId.get(String(u.id));
      const layout = part.leaf.layout_();
      const next = part.leaf.nextRecord_(record, u.changes, user, layout, now);
      return this.planRow_({ part, row: record._row, base: undefined, current: record }, next);
    });
    const groups = this.groupByPartition_(inserts);
    const insertParts = [...groups.keys()].map((key) => this.writablePart_(key));
    gssdb_loadHeaders_(insertParts.map((p) => p.leaf));
    /** @type {GssdbRecord[]} */
    const inserted = new Array(inserts.length);
    /** @type {any[]} */
    const insertRequests = [];
    for (const p of insertParts) {
      const layout = p.leaf.layout_();
      p.leaf.assertFirstHeader_(layout);
      const indexes = groups.get(p.entry.key);
      indexes.forEach((i) => { inserted[i] = p.leaf.batchInsertRecord_(inserts[i], user, now); });
      insertRequests.push(gssdb_appendCellsRequest_(p.leaf.sheet_().getSheetId(), indexes.map((i) => p.leaf.toRow_(inserted[i], layout))));
    }
    const appended = insertParts.map((p) => ({ leaf: p.leaf, before: p.leaf.lastRow_, count: groups.get(p.entry.key).length }));
    const tables = [...new Set([...rowPlans.flatMap((p) => p.tables), ...insertParts.map((p) => p.leaf)])];
    return {
      ok: true,
      requests: [...rowPlans.flatMap((p) => p.requests), ...insertRequests],
      moves: rowPlans.flatMap((p) => p.moves),
      spreadsheetIds: tables.map((t) => t.spreadsheetId_()),
      tables,
      inserted,
      updated: rowPlans.map((p) => p.record),
      done: () => {
        tables.forEach((t) => {
          t.records_ = null;
          t.lastRow_ = null;
        });
        appended.forEach(({ leaf, before, count }) => gssdb_flushIfLong_(leaf, before, before + count));
      },
    };
  }

  /**
   * gssdbDeleteRecords_ で消すレコードを、区画の表ごとに分ける（レコードの区画の列の値で区画を決める）
   * @param {GssdbRecord[]} records
   * @return {{ table: GssdbTable, records: GssdbRecord[] }[]}
   */
  deleteTargets_(records) {
    const parts = this.parts_();
    /** @type {Map<GssdbTable, GssdbRecord[]>} */
    const byLeaf = new Map();
    for (const r of records) {
      const key = this.partitionKeyOf_(r[this.def.partition.column]);
      const part = parts.find((p) => p.entry.key === key);
      if (!part) {
        throw new Error(`gssdbDeleteRecords_: 表「${this.def.sheetName}」の区画「${key}」が目録にありません（読んだレコードを渡してください）。`);
      }
      this.assertWritable_(part);
      if (!byLeaf.has(part.leaf)) byLeaf.set(part.leaf, []);
      byLeaf.get(part.leaf).push(r);
    }
    return [...byLeaf].map(([table, rs]) => ({ table, records: rs }));
  }

  /**
   * シートの形の変更: 目録をシートから読み直し、目録にある全部の区画のシート（SpreadsheetApp）
   * @return {GoogleAppsScript.Spreadsheet.Sheet[]}
   */
  sheets_() {
    gssdb_loadCatalog_(this.catalog_, { noCache: true });
    return this.parts_().map((p) => p.leaf.sheet_());
  }
}

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ entry: GssdbCatalogEntry, leaf: GssdbTable }} GssdbPart 区画（目録の行と、区画の表）
 * @typedef {{ part: GssdbPart, row: number, base: any[]|undefined, current: GssdbRecord }} GssdbFound
 *   見つけた行。base: 読んだ行の値（定義の列のいちばん右まで。人が足した列を残すため）
 * @typedef {{ requests: any[], spreadsheetIds: string[], tables: GssdbTable[], record: GssdbRecord, moves: GssdbIndexItem[],
 *   done: () => void }} GssdbRowPlan
 *   1 行の書き込み。moves: 索引に足す項目（索引の列の値を変える更新）。done: 書いたあとに、手元の読んだ内容を直す
 */
