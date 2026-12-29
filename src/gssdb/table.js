/**
 * 1 つのシートを 1 つの表として読み書きする。gssdbOpen_ で開く。
 * 区画の表（partitionedTable.js）も、区画ごとのシートをこれで読み書きする。
 *
 * - 1 行目が見出し、2 行目からデータ。列は見出しの名前（定義の columns の name）で引く。シートの列の並びは自由に変えてよい。
 * - versioned の表は、各行の「版」で楽観的な排他をする（読み込んだときの版と違えば更新しない）。
 * - 書き込みはロックの中で呼ぶこと（gssdbWithScriptLock_）。この層では、採番と索引を書くとき以外はロックを取らない。
 * - 行は消さない（論理削除。ADR 0005）。削除は削除の列（key が deleted）を true にし、読み込みはその行を飛ばす。
 *   行番号がずれないので、読んだ行番号（_row・rowHint）がいつも当たる。行を取り除くのは、利用を止めて人が実行する表の整理だけ（vacuum.js）。
 * - 読み書きは Sheets API で行う（sheetsApi.js）。SpreadsheetApp を使うのは、DB の準備（ensureSheet_）と、
 *   シートの有無の確認・シートの番号（spreadsheets.batchUpdate に使う）の取得だけ。
 * - 1 つのインスタンス（= 1 回の実行）の中では、読んだレコードと列の位置を使い回す。
 *   insertMany・update は書いた内容を手元のレコードにも反映するので、書いたあとに読み直さなくてよい。
 * - update は、排他のため使い回しをせず、その行を読み直して版を比べる。
 * - 書くのは、定義の列のいちばん右の列まで（その右に人が足した列・数式には触らない）。
 * - 定義に indexes がある表（索引のある表）は、列の値の順に並べた索引を持ち（indexSheet.js）、readRange・readBy・ID で探すときに、
 *   要る行だけを読む（indexRead.js）。索引が今のシートと合わなければ（人が行を消した・並べ替えたなど）、全部を読む。
 *   足した行は、たまってからまとめて索引に入れる。索引の列を変える更新だけは、中で全員共通のロックを取り、索引も書く（indexWrite.js）。
 *
 * レコードは { key: 値 } のオブジェクト。空のセルは null。_row にシートの行番号を入れて返す（場所の手がかり。保存には使わない）。
 * 区画の表の区画では、_partition に区画のキーも入れる（partitionedTable.js）。
 * rowHint の行がシートの行数より下なら（人がシートの下の空行を消したなど）、外れた rowHint と同じく ID 列から探す。
 * 末尾が _ のメソッドは、フレームワークの中だけで使う。
 */
class GssdbTable {
  /**
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
   * @param {GssdbTableDef} def
   * @param {GssdbDef} dbDef
   */
  constructor(spreadsheet, def, dbDef) {
    /** 表の定義（読むだけ。シート名をメッセージに出すときなどに使う） */
    this.def = def;
    this.spreadsheet_ = spreadsheet;
    this.dbDef_ = dbDef;
    /** @type {GssdbColumn[]} */
    this.columns_ = gssdb_resolveColumns_(dbDef, def);
    /** 削除の列（どの表にもある） */
    this.deletedColumn_ = this.columns_.find((c) => c.key === GSSDB_DELETED_KEY);
    /** ID の列（versioned の表だけ） */
    this.idColumn_ = def.versioned ? this.columns_.find((c) => c.key === "id") : null;
    /** @type {GssdbSequence|null} 連番の採番の記録（連番の表だけ。区画の表の区画では、区画の表が番号を付けるので null） */
    this.sequence_ = gssdb_isSequential_(def) ? new GssdbSequence(spreadsheet, dbDef, def.sheetName) : null;
    /** @type {string|null} 区画の表の区画なら、その区画のキー（レコードの _partition に入れる。区画の表が入れる） */
    this.partitionKey_ = null;
    /** @type {GssdbColumn[]} 索引の列（定義に indexes があるとき。先頭は ID） */
    this.indexes_ = gssdb_indexColumnsOf_(def, this.columns_);
    // 共有のキャッシュから読んだ内容は、ほかの人の書き込みより古いことがあり、gssdbWriteBatch_ はその内容で版を比べてしまう（ADR 0010）
    if (def.versioned && def.cached) {
      throw new Error(`表「${def.sheetName}」: versioned の表はキャッシュできません（cached を外してください）。`);
    }
    // versioned でない表の書き込み（updateMasterRows など）では呼ばないので、書いても値が入らないことに気づけるよう Error にする
    const hooks = ["onInsert", "onUpdate", "onDelete"].filter((name) => def[name]);
    if (!def.versioned && hooks.length) {
      throw new Error(`表「${def.sheetName}」: ${hooks.join("・")} は versioned の表だけに書けます。`);
    }
    /** @type {Set<string>} 更新で変えられない列 */
    this.fixedKeys_ = new Set([...GSSDB_VERSIONED_KEYS, ...(dbDef.fixedKeys || [])]);
    /** @type {Set<string>} この実行の中で読んだ、削除の行の ID（消した ID で行を足し直さないため） */
    this.deletedIds_ = new Set();
    /** @type {GoogleAppsScript.Spreadsheet.Sheet|null} */
    this.sheetCache_ = null;
    /** @type {{ [key: string]: any }|null} */
    this.layoutCache_ = null;
    /** @type {GssdbRecord[]|null} この実行の中で読んだ、すべてのレコード */
    this.records_ = null;
    /** @type {number|null} 最後まで読んだときの、シートの値のある最後の行（最後まで読んでいなければ null） */
    this.lastRow_ = null;
    /** @type {Map<string, GssdbRecord>} 索引のある表で、全部を読まずに読んだ行（ID → 行。この表に書くまで） */
    this.seen_ = new Map();
    /** @type {{ key: string, spans: GssdbIndexSpan[], records: GssdbRecord[] }[]} 索引で読んだ範囲と、その行（この表に書くまで） */
    this.indexReads_ = [];
    /** @type {GssdbIndexGuide|null} この実行の中で読んだ、索引の案内 */
    this.guide_ = null;
    /** @type {GssdbIndexState|null} この実行の中で読んだ、索引に載せた最後の行の記録 */
    this.state_ = null;
    /** @type {GoogleAppsScript.Spreadsheet.Sheet|null} */
    this.indexSheetCache_ = null;
    /** records_ をキャッシュから読んだか（cache.js） */
    this.fromCache_ = false;
    /** @type {GssdbPicks} preload の行の指定・readBy で読んだ、一部の行（get・readBy だけが使う。区画の表の区画では、全部の区画で 1 つ） */
    this.picks_ = gssdb_newPicks_();
    /** @type {string|null} */
    this.spreadsheetIdCache_ = null;
  }

  /**
   * すべての行を読む（見出しとデータを 1 回で読む。この実行の中では 2 回目から読み直さない）。
   * 複数の表をまとめて読むときは、先に gssdbLoad_ で読んでおく。
   * @return {GssdbRecord[]}
   */
  readAll() {
    if (!this.isLoaded_()) {
      gssdbLoad_([this]);
    }
    return this.records_.map((r) => ({ ...r }));
  }

  /**
   * ID の行（無ければ null）。readAll と同じ読み込み（1 回の呼び出し）から探す。
   * 見出し・ID 列・行を別々に読むより呼び出しが少なく、同じ実行の中で一覧を作るときにも使い回せる。
   * 索引のある表は、全体を読まずに、索引でその行だけを読む（2 回。案内がキャッシュに無ければ 3 回。多くの行を引くときは
   * readRange・readAll で読む）。見つからなければ ID 列から探す。
   * preload の行の指定で読んだ行は、読み直さずに返す（この表に書くまで）。
   * @param {string|number} id
   * @return {GssdbRecord|null}
   */
  get(id) {
    if (!this.isLoaded_() && this.picks_.rows.has(String(id))) {
      const picked = this.picks_.rows.get(String(id));
      return picked ? { ...picked } : null;
    }
    if (!this.isLoaded_() && !this.canFindById_()) {
      this.readAll();
    }
    const found = this.known_(id);
    if (found || this.isLoaded_()) {
      return found ? { ...found } : null;
    }
    const [record] = this.findRecords_([{ id }]);
    return record ? { ...record } : null;
  }

  /**
   * column の値が from 以上・to 未満の行（どちらも省ける。値が空の行は、どの範囲にも入らない）。
   * 返す順は column の値の順（同じ値はシートの行の順）。表の形（区画・索引）によらず同じ結果・同じ順になる。
   * 比べられる列（数値・日付・日時・文字の列）ならどの列でもよい。
   * column に索引が無い・from も to も省いたときは、全体を読んで（gssdbLoad_ と同じ 1 回。preload の表も同じリクエスト）、値で絞る。
   * 読んだ全体は、この実行の中で使い回す。
   * column に索引があれば、範囲の行と、まだ索引に無い行だけを読む（indexRead.js。2 回。案内がキャッシュに無ければ 3 回。preload の表は
   * 1 回目）。読んだ範囲は、この表に書くまで使い回す。表の多くに当たる範囲なら、全部を読む。
   * 索引が今のシートと合わなければ、console.warn を出して全部を読む。
   * @param {string} column 列の key
   * @param {{ from?: any, to?: any, preload?: GssdbAnyTable[] }} [options]
   *   from・to: 列の値と同じ種類の値（日付の列なら Date）。preload: 同じリクエストで全体を読む表（同じスプレッドシート）
   * @return {GssdbRecord[]}
   */
  readRange(column, { from, to, preload = [] } = {}) {
    gssdb_assertRangeColumn_(this, column);
    gssdb_assertPreloadTables_(preload);
    return gssdb_pickRange_(gssdb_rangeRecords_([this], column, from, to, preload), column, from, to);
  }

  /**
   * 列の値が同じ行（シートの行の順）。readBy(column, value) か、readBy({ column: value, … })（すべての条件に合う行）。
   * 値が配列なら、どれかと同じ行（空の配列なら、通信せずに空）。どの型の列でもよい（boolean の列の空のセルは false）。
   * 条件の列のどれかに索引があれば、索引で読む（2 回。案内がキャッシュに無ければ 3 回。ほかの条件は、読んだ行を絞る）。
   * 索引が無ければ、ID・条件の列・削除の列だけを先に読み、合う行だけを読む（readBy.js。見出しを読んでいれば 2 回、
   * いなければ 3 回。合う行が無ければ 1 回少ない）。条件が「boolean の列が false」だけのときと、versioned でない表は、全部を読む（1 回）。
   * 読んだ行は、同じ条件の readBy だけが使い回す（この表に書くまで。ほかの読み方は、全部を読んだとは扱わない）。
   * 区画の表で、条件に区画の列があれば、その値の区画だけを読む（GssdbPartitionedTable.readBy）。
   * いくつかの表をまとめて読むときは、先に gssdbLoad_([{ table, by }, …]) で読んでおく。
   * @param {string | { [key: string]: any }} column 列の key か、列の key → 値
   * @param {any} [value] 列の値と同じ種類の値（日付の列なら Date）。空（null・undefined・""）は Error
   * @return {GssdbRecord[]}
   */
  readBy(column, value) {
    return gssdb_readBy_(this, column, value);
  }

  /**
   * いくつかの列だけを読む（大きな表の全体を読まずに、並び順を決めるなど）。
   * readAll 済みならそれを使う。そうでなければ、見出し（読んでいなければ）と列を読む（列と削除の列をまとめて 1 回）。
   * 空の行と削除の行は飛ばす。この実行の中では使い回さない（readAll の代わりにはならない）。
   * @param {string[]} keys
   * @return {GssdbRecord[]} keys の項目と _row（区画なら _partition も）だけのレコード
   */
  readColumns(keys) {
    if (this.isLoaded_()) {
      return this.records_.map((r) => Object.assign(this.placeOf_(r._row), Object.fromEntries(keys.map((key) => [key, r[key]]))));
    }
    const { columns, ranges } = this.columnRanges_(keys);
    return this.recordsFromColumns_(columns, this.batchGet_(ranges));
  }

  /**
   * キャッシュから読んでいたら、シートから読み直す（読み直したらキャッシュも新しくなる）。
   * キャッシュが古いかもしれないとき（保存の確認で値が見つからないなど）に使う。
   * @return {boolean} 読み直したか（キャッシュから読んでいなければ、すでにシートの内容なので読み直さない）
   */
  reloadIfCached() {
    if (!this.fromCache_) {
      return false;
    }
    this.records_ = null;
    gssdbLoad_([this], { noCache: true });
    return true;
  }

  /**
   * 行を末尾に追加する（versioned の表は ID・版を付け、定義の onInsert の値を重ねる。ID はあればそれを使い、無ければ定義の付け方
   * （system.id.generate）で付ける）。
   * 連番の表は、全員共通のスクリプトのロックの中で（中で取る。入れ子でよい）、見出しと一緒に採番の記録を読み、先に番号を進めてから
   * append する（読み込み 1 回・書き込み 2 回。append が失敗しても欠番になるだけ）。
   * 削除の列は false にする（true の行は Error）。
   * Sheets API の append で書く（最終行を調べずに済み、シートの行が足りなければ広げてくれる）。
   * append は表の途中に空の行があると、そこに書くことがある（読み込みは空行を飛ばすので、レコードとしては問題ない）。
   * 索引のある表も、索引は書かず、ロックも取らない。足した行は「まだ索引に無い行」として、読むたびに読まれる。
   * まだ索引に無い行が GSSDB_INDEX_TAIL_ROWS 行たまったときだけ、足したあとに、ロックを取ってまとめて索引に入れる（indexWrite.js）。
   * @param {{ [key: string]: any }[]} records
   * @param {string} [user]
   * @return {GssdbRecord[]} 追加したレコード
   */
  insertMany(records, user) {
    if (!records.length) {
      return [];
    }
    gssdb_assertNotDeleted_(this, records);
    return this.sequence_ ? gssdbWithScriptLock_(() => this.insertRows_(records, user)) : this.insertRows_(records, user);
  }

  /**
   * 連番を count 個、先に取る（親と子の行を一緒に足すなど、書く前に ID が要るとき）。取った番号は insertMany・gssdbWriteBatch_ の
   * 追加の id に渡す（使わなければ欠番になる）。中で全員共通のスクリプトのロックを取る（読み込み 1 回・書き込み 1 回）
   * @param {number} count
   * @return {number[]}
   */
  reserveIds(count) {
    if (!this.sequence_) {
      throw new Error(`表「${this.def.sheetName}」は reserveIds できません（system.id.generate が sequential の表だけ）。`);
    }
    return this.sequence_.reserve_(count);
  }

  /**
   * insertMany の中身（連番の表は、スクリプトのロックの中で呼ぶ）
   * @param {{ [key: string]: any }[]} records
   * @param {string} [user]
   * @return {GssdbRecord[]}
   */
  insertRows_(records, user) {
    const sequenceValues = gssdb_loadHeaders_([this], { sequence: this.sequence_, withState: true });
    const layout = this.layout_();
    this.assertFirstHeader_(layout);
    const { rows: withIds, request } = this.issueIds_(records, sequenceValues);
    const ctx = { user: user || "", now: new Date() };
    const prepared = withIds.map((r) => (this.def.versioned
      ? this.insertRecord_({ ...r, version: 1, [GSSDB_DELETED_KEY]: false }, ctx)
      : { ...r, [GSSDB_DELETED_KEY]: false }));
    const rows = prepared.map((r) => this.toRow_(r, layout));
    if (request) {
      gssdb_batchUpdate_("insertMany", [this, this.sequence_], [this.spreadsheetId_()], [request]);
    }
    const start = this.append_(rows);
    if (gssdb_isCachedTable_(this)) {
      gssdb_removeCache_([this]);
    }
    // 書いた値を読み直したときと同じ形（列の定義にある項目だけ、空は null、日時は秒まで）にして手元にも足す
    const inserted = rows.map((row, i) => this.fromApiRow_(row, layout, start + i));
    if (this.records_) {
      this.records_.push(...inserted);
      this.lastRow_ = Math.max(this.lastRow_ || 0, start + rows.length - 1);
    }
    gssdb_afterAppend_(this, inserted);
    return inserted.map((r) => ({ ...r }));
  }

  /**
   * ID の行の一部の項目を更新する（versioned の表だけ）。排他のため、その行は必ず読み直す。
   * 呼び出しの回数を減らすため:
   * - rowHint（画面が覚えている行番号）があれば、その行だけを読んで ID を確かめる（見出しを読んでいなければ、同じリクエストで読む）。
   *   違えば ID 列から探し直す（索引のある表は、その前に、索引で探す）。
   * - preload の表は、行と同じリクエストで全体を読む。{ table, id, rowHint, partitionHint } を渡せば、その行だけを読み、
   *   guard の中の table.get(id) がそれを返す（rowHint が無い・外れたときは、guard の前に ID で探す。preload.js）。
   * - guard は、読み直した行（と preload の表・行）で、書いてよいかを確かめる（書けなければ GssdbError などを投げる）。
   * 版を 1 上げ、定義の onUpdate の値を重ねる。
   * 削除の列を true にすれば、その行を消す（onUpdate も呼ぶ。消した行は読み込みに出てこない）。
   * 索引の列の値を変えるときは、中で全員共通のスクリプトのロックを取り、行を読み直してから、行と索引を 1 回で書く（読み込みが 1 回増える。
   * 関数の changes・onUpdate が索引の列を変えるときは、ロックの中で始めからやり直すので、changes の関数・guard が 2 回呼ばれる）。
   * @param {string|number} id
   * @param {{ [key: string]: any } | ((current: GssdbRecord) => { [key: string]: any })} changes
   *   { key: 新しい値 }（ID・版と定義の fixedKeys の列は変えられない。Error）。読み直した行から決めるときは、その行を受け取る関数
   *   （版を比べたあとに呼ぶ）
   * @param {{ expectedVersion?: number, user?: string, rowHint?: number, partitionHint?: string, preload?: GssdbPreload[],
   *   guard?: (current: GssdbRecord) => void }} [options]
   *   expectedVersion: 読み込んだときの版（違えば更新しない）。partitionHint: 読んだレコードの _partition（区画の表だけが使う。ここでは使わない）
   * @return {{ ok: true, record: GssdbRecord, conflict?: undefined } | { ok: false, conflict: true, record: GssdbRecord }}
   */
  update(id, changes, { expectedVersion, user, rowHint, preload = [], guard } = {}) {
    if (!this.def.versioned) {
      throw new Error(`表「${this.def.sheetName}」は update できません。`);
    }
    const result = gssdb_withIndexLock_([{ table: this, changes: [changes] }], () => this.writeOne_(id,
      (current, layout) => this.nextRecord_(current, typeof changes === "function" ? changes({ ...current }) : changes, user, layout),
      { expectedVersion, rowHint, preload, guard },
      "対象の行が見つかりません（削除されたか、ID が変わりました）。再読み込みしてください。"));
    if (result.ok) {
      this.settleLoaded_(result.record);
    }
    return result.ok ? { ok: true, record: { ...result.record } } : result;
  }

  /**
   * 複数の行の一部の項目を、まとめて更新する（versioned の表だけ。範囲の貼り付けなど）。
   * update と同じく、行は必ず読み直して版を比べる。呼び出しは、行番号の当たり（rowHint）が合っていれば
   * 読み込み 1 回（見出しを読んでいなければ同じリクエストで読む）と書き込み 1 回（Values.batchUpdate）。
   * 当たりが外れた行だけ、ID 列から探し直す（読み込みが 2 回増える）。
   * 索引の列の値を変える行があれば、update と同じくロックの中で行い、行と索引を 1 回で書く。
   * 1 つの行の版が違っても、ほかの行は更新する（結果は行ごと）。
   * preload は update と同じ（同じ表の行をいくつ指定してもよい）。guard は、読み直した行（と preload の表・行）で書いてよいかを確かめ、
   * 書けなければ理由（文字列）を返す。その行は書かず rejected にする（ほかの行は書く）。
   * @param {{ id: string|number, changes: { [key: string]: any } | ((current: GssdbRecord) => { [key: string]: any }),
   *           expectedVersion?: number, rowHint?: number, partitionHint?: string }[]} updates
   *   同じ ID は 1 回だけ。changes は update と同じ（関数も可）。partitionHint は update と同じ（ここでは使わない）
   * @param {string} [user]
   * @param {{ preload?: GssdbPreload[], guard?: (current: GssdbRecord) => string }} [options]
   * @return {({ ok: true, record: GssdbRecord } | { ok: false, conflict: true, record: GssdbRecord } | { ok: false, notFound: true }
   *   | { ok: false, rejected: string, record: GssdbRecord })[]} updates と同じ順
   */
  updateMany(updates, user, { preload = [], guard } = {}) {
    if (!this.def.versioned) {
      throw new Error(`表「${this.def.sheetName}」は updateMany できません。`);
    }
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
   * @param {{ id: string|number, changes: any, expectedVersion?: number, rowHint?: number }[]} updates
   * @param {string|undefined} user
   * @param {GssdbPreload[]} preload
   * @param {((current: GssdbRecord) => string)|undefined} guard
   * @return {any[]}
   */
  updateRows_(updates, user, preload, guard) {
    // 1. 行番号の当たりの行を、まとめて読む（見出しを読んでいなければ、同じリクエストで）
    const hints = updates.map((u) => (Number.isInteger(u.rowHint) && u.rowHint >= 2 ? u.rowHint : null));
    const hintRows = [...new Set(hints.filter((r) => r !== null))];
    const cellsOfRow = new Map();
    if (hintRows.length) {
      const got = this.readHintRows_(hintRows, preload);
      if (got) hintRows.forEach((r, i) => cellsOfRow.set(r, got[i][0] || []));
    }
    // 索引で探すなら、見出しも同じ回で読むので、ここでは読まない
    if (!this.canFindById_()) this.layout_();
    /** @type {({ row: number, values: any[] } | null)[]} */
    const located = updates.map((u, i) => {
      const cells = hints[i] !== null ? cellsOfRow.get(hints[i]) : null;
      return cells && this.isLiveRowOf_(cells, this.layout_(), u.id) ? { row: hints[i], values: cells } : null;
    });
    // 2. 当たりが外れた行は、ID 列から探して読む（ID 列 1 回・行 1 回）
    let missing = updates.map((u, i) => (located[i] ? -1 : i)).filter((i) => i >= 0);
    if (missing.length && this.canFindById_()) {
      const near = this.findNear_(missing.map((i) => updates[i].id), preload);
      missing.forEach((i, k) => { if (near[k] && !near[k].deleted) located[i] = { row: near[k].row, values: near[k].cells }; });
      missing = missing.filter((i, k) => !near[k]);
    }
    const layout = this.layout_();
    if (missing.length) {
      const rows = this.findRows_(layout, missing.map((i) => updates[i].id));
      const found = missing.filter((i, k) => rows[k]);
      if (found.length) {
        const got = this.readMore_(found.map((i) => {
          const row = rows[missing.indexOf(i)];
          return this.rangeName_(`${row}:${row}`);
        }), preload);
        found.forEach((i, k) => { located[i] = { row: rows[missing.indexOf(i)], values: got[k][0] || [] }; });
      }
    }
    // 3. 書いてよいかを確かめ、版を比べ、書く行を作る
    if (guard) {
      this.ensureLoaded_(preload);
    }
    /** @type {any[]} */
    const results = [];
    const data = [];
    const written = [];
    /** @type {GssdbRecord[]} */
    const settled = [];
    /** @type {GssdbIndexItem[]} */
    const moves = [];
    const now = new Date();
    updates.forEach((u, i) => {
      if (!located[i]) {
        results.push({ ok: false, notFound: true });
        return;
      }
      const { row, values } = located[i];
      const base = gssdb_padRow_(values, layout._dataWidth).slice(0, layout._dataWidth);
      const current = this.fromApiRow_(base, layout, row);
      const rejected = guard ? guard({ ...current }) : "";
      if (rejected) {
        results.push({ ok: false, rejected, record: current });
        return;
      }
      if (u.expectedVersion !== undefined && u.expectedVersion !== null && current.version !== u.expectedVersion) {
        results.push({ ok: false, conflict: true, record: current });
        return;
      }
      const changes = typeof u.changes === "function" ? u.changes({ ...current }) : u.changes;
      const out = this.toRow_(this.nextRecord_(current, changes, user, layout, now), layout, base);
      data.push({ range: this.rangeName_(`A${row}:${gssdbColumnLetter_(layout._dataWidth)}${row}`), values: [out] });
      const record = this.fromApiRow_(out, layout, row);
      written.push({ row, out });
      settled.push(record);
      moves.push(...gssdb_indexMoves_(this, current, record, row));
      results.push({ ok: true, record });
    });
    // 4. まとめて書く（1 回。索引の列の値を変えた行があれば、索引も同じ 1 回で）
    if (data.length) {
      if (moves.length) {
        this.writeRowsWithIndex_("updateMany", written, moves);
      } else {
        gssdb_callSheetsApi_([this], () => Sheets.Spreadsheets.Values.batchUpdate(
          { valueInputOption: "RAW", data }, this.spreadsheetId_()));
      }
      settled.forEach((record) => this.settleLoaded_(record));
    }
    return results.map((r) => ("record" in r ? { ...r, record: { ...r.record } } : r));
  }

  /**
   * versioned でない表（マスタ。ID・版が無い）の行の一部の列を、行番号（読んだレコードの _row）で更新する。
   * 行の内容が読んだときのままかは、呼ぶ側がロックの中で確かめる。
   * 変える列のセルだけを書くので、人が足した列・数式には触らない。削除の列を true にすれば、その行を消す。
   * @param {{ row: number, changes: { [key: string]: any } }[]} updates
   */
  updateMasterRows(updates) {
    if (this.def.versioned) {
      throw new Error(`表「${this.def.sheetName}」は updateMasterRows できません（update を使う）。`);
    }
    const layout = this.layout_();
    const data = updates.flatMap(({ row, changes }) => Object.entries(changes).map(([key, value]) => {
      const col = this.columns_.find((c) => c.key === key);
      if (!col) throw new Error(`項目「${key}」は表「${this.def.sheetName}」にありません。`);
      return { range: this.rangeName_(`${gssdbColumnLetter_(layout[key] + 1)}${row}`), values: [[gssdb_toCell_(col, value)]] };
    }));
    if (!data.length) return;
    gssdb_callSheetsApi_([this], () => Sheets.Spreadsheets.Values.batchUpdate({ valueInputOption: "RAW", data }, this.spreadsheetId_()));
    if (gssdb_isCachedTable_(this)) {
      gssdb_removeCache_([this]);
    }
    for (const { row, changes } of updates) {
      const record = (this.records_ || []).find((r) => r._row === row);
      if (!record) continue;
      Object.assign(record, changes);
      if (record[GSSDB_DELETED_KEY] === true) this.forgetLoaded_([record]);
    }
  }

  /**
   * ID の行を削除する（versioned の表だけ。論理削除）。行は消さず、削除の列を true にし、版を 1 上げ、定義の onDelete の値を重ねる。
   * 消した行は読み込みに出てこず、update などでは「見つかりません」になる。
   * 排他のため、その行を読み直して版を比べる。rowHint・preload・guard は update と同じ
   * （rowHint が合っていれば、読み込み 1 回・書き込み 1 回）。
   * @param {string|number} id
   * @param {{ expectedVersion?: number, user?: string, rowHint?: number, partitionHint?: string, preload?: GssdbPreload[],
   *   guard?: (current: GssdbRecord) => void }} [options]
   *   expectedVersion: 読み込んだときの版（違えば削除しない）。user: onDelete に渡す。partitionHint は update と同じ（ここでは使わない）
   * @return {{ ok: true, record: GssdbRecord, conflict?: undefined } | { ok: false, conflict: true, record: GssdbRecord }}
   *   record: 消した行（削除の列が true）
   */
  deleteById(id, { expectedVersion, user, rowHint, preload = [], guard } = {}) {
    if (!this.def.versioned) {
      throw new Error(`表「${this.def.sheetName}」は deleteById できません。`);
    }
    const now = new Date();
    const result = this.writeOne_(id,
      (current) => ({ ...current, ...this.deleteChanges_(current, user, now) }),
      { expectedVersion, rowHint, preload, guard },
      "対象の行が見つかりません（すでに削除されたか、ID が変わりました）。再読み込みしてください。");
    if (result.ok) {
      this.forgetLoaded_([result.record]);
    }
    return result.ok ? { ok: true, record: { ...result.record } } : result;
  }

  /**
   * データの行をすべて書き換える（データの移行・初期値の入れ直し用）。見出しの行は残す。
   * 連番の表は、渡された ID を残し、無い行には続きの番号を付ける。番号は、渡された ID のいちばん大きいものまで先に進める
   * （小さくはしない。中で全員共通のスクリプトのロックを取る）。
   * versioned の表は、ID が無ければ定義の付け方で付け、版を 1 にし、定義の onInsert の値を重ねる
   * （移行で前の値を残したい列は、onInsert でレコードの値を優先する）。
   * 削除の列はレコードの値のまま書く（移行で、消した行も移せるように）。
   * 索引のある表は、全員共通のスクリプトのロックの中で、先に索引を消し、書いたあとに作り直す。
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

  /** この実行の中で読んだ内容（レコード・列の位置・索引）を捨てる（次に使うときにシートから読み直す。キャッシュは消さない） */
  clearCache() {
    this.sheetCache_ = null;
    this.layoutCache_ = null;
    this.records_ = null;
    this.lastRow_ = null;
    this.guide_ = null;
    this.state_ = null;
    this.indexSheetCache_ = null;
    this.deletedIds_ = new Set();
    this.fromCache_ = false;
    this.forgetPartial_();
  }

  // ---------- ここから下は、フレームワークの中だけで使う ----------

  /**
   * replaceAll の中身（連番の表は、スクリプトのロックの中で呼ぶ）
   * @param {{ [key: string]: any }[]} records
   * @param {string} [user]
   */
  replaceRows_(records, user) {
    const sequenceValues = gssdb_loadHeaders_([this], { sequence: this.sequence_ });
    const layout = this.layout_();
    this.assertFirstHeader_(layout);
    const { rows: withIds, request } = this.issueIds_(records, sequenceValues, { adopt: true });
    if (request) {
      gssdb_batchUpdate_("replaceAll", [this.sequence_], [this.sequence_.spreadsheetId_()], [request]);
    }
    this.records_ = null;
    this.lastRow_ = null;
    // 途中で失敗したときに、前の行の索引で新しい行を読み落とさないよう、先に消す
    if (this.indexes_.length) gssdb_dropIndex_(this);
    gssdb_callSheetsApi_([this], () => Sheets.Spreadsheets.Values.clear(
      {}, this.spreadsheetId_(), this.rangeName_(`A2:${gssdbColumnLetter_(layout._dataWidth)}`)));
    if (gssdb_isCachedTable_(this)) {
      gssdb_removeCache_([this]);
    }
    const ctx = { user: user || "", now: new Date() };
    const prepared = withIds.map((r) => (this.def.versioned ? this.insertRecord_({ ...r, version: 1 }, ctx) : r));
    const rows = prepared.map((r) => this.toRow_(r, layout));
    if (rows.length) this.append_(rows);
    if (this.indexes_.length) gssdb_buildIndex_(this);
  }

  /**
   * 足す行に ID を付ける。連番なら、番号を書くリクエストも返す（番号が変わらなければ null）。
   * 区画の表の区画では、区画の表がすでに付けているので、確かめるだけになる
   * @param {{ [key: string]: any }[]} records
   * @param {any[][]|null} sequenceValues 採番の記録のシートの値（連番の表だけ）
   * @param {{ adopt?: boolean }} [options] GssdbSequence.assign_ と同じ
   * @return {{ rows: { [key: string]: any }[], request: any }}
   */
  issueIds_(records, sequenceValues, options) {
    if (!this.sequence_) {
      return { rows: gssdb_fillIds_(this, records), request: null };
    }
    const state = this.sequence_.parse_(sequenceValues);
    const before = state.last;
    const rows = this.sequence_.assign_(records, state, options);
    return { rows, request: state.last === before ? null : this.sequence_.writeRequest_(sequenceValues, state) };
  }

  /**
   * readBy・gssdbLoad_ の条件で読む表（1 つのシートの表なので、いつもこの表）
   * @param {GssdbCondition[]} conditions
   * @return {GssdbTable[]}
   */
  leavesBy_(conditions) {
    return [this];
  }

  /** 索引で、ID の行だけを読めるか（索引のある表には、ID の索引もある） */
  canFindById_() {
    return this.indexes_.length > 0;
  }

  /**
   * この実行の中で読んだ、ID の行（全部を読んでいなければ、索引で読んだ行だけから探す。無ければ undefined）
   * @param {string|number} id
   * @return {GssdbRecord|undefined}
   */
  known_(id) {
    return this.records_ ? this.records_.find((r) => String(r.id) === String(id)) : this.seen_.get(String(id));
  }

  /**
   * 索引のある表で、全部を読まずに読んだ行を、この表に書くまで使い回せるようにする
   * @param {GssdbRecord} record
   */
  remember_(record) {
    if (!this.indexes_.length || gssdb_isEmptyId_(record.id)) return;
    if (record[GSSDB_DELETED_KEY] === true) this.deletedIds_.add(String(record.id)); else this.seen_.set(String(record.id), record);
  }

  /** 一部だけを読んだ行を捨てる（この表に書いたとき） */
  forgetPartial_() {
    this.seen_ = new Map();
    this.indexReads_ = [];
    gssdb_clearPicks_(this.picks_);
  }

  /**
   * この実行の中で読んだ、索引の列の値が spans に入る行を含む行（読んでいなければ null）
   * @param {string} key 索引の列の key
   * @param {GssdbIndexSpan[]} spans
   * @return {GssdbRecord[]|null}
   */
  coveredRead_(key, spans) {
    if (this.records_) return this.records_;
    const read = this.indexReads_.find((r) => r.key === key && spans.every((span) => r.spans.some((own) => gssdb_spanContains_(own, span))));
    return read ? read.records : null;
  }

  /**
   * 索引で、ID の行を探す（gssdb_findByIds_。1 つのシートの表では、削除の行が見つかれば、その ID の行はほかに無い）
   * @param {(string|number)[]} ids
   * @param {GssdbPreload[]} [preload]
   */
  findNear_(ids, preload) {
    return gssdb_findByIds_(ids.map((id) => ({ id, tables: [this] })), preload).found;
  }

  /**
   * ID の行を、全体を読まずに探して読む（見つからない・削除の行なら null）。索引のある表は、索引で探し（findNear_）、
   * 残りを ID 列から探す（ID 列 1 回・行 1 回）
   * @param {{ id: string|number, partitionHint?: string }[]} items 同じ ID は 1 つだけ。partitionHint は区画の表だけが使う
   * @return {(GssdbRecord|null)[]} items と同じ順
   */
  findRecords_(items) {
    const ids = items.map(({ id }) => id);
    /** @type {(GssdbRecord|null)[]} */
    const found = ids.map(() => null);
    let missing = ids.map((_, i) => i);
    if (this.canFindById_()) {
      const near = this.findNear_(ids);
      near.forEach((n, i) => { if (n && !n.deleted) found[i] = this.fromApiRow_(n.cells, this.layout_(), n.row); });
      missing = missing.filter((i) => !near[i]);
    }
    if (!missing.length) return found;
    const layout = this.layout_();
    const rows = this.findRows_(layout, missing.map((i) => ids[i]));
    const hits = missing.map((i, k) => ({ i, row: rows[k] })).filter(({ row }) => row);
    if (hits.length) {
      const got = this.batchGet_(hits.map(({ row }) => this.rangeName_(`${row}:${row}`)));
      hits.forEach(({ i, row }, k) => {
        found[i] = this.fromApiRow_(got[k][0] || [], layout, row);
        this.remember_(found[i]);
      });
    }
    return found;
  }

  /**
   * readColumns で読む範囲（keys の列と、削除の列。見出しを読んでいなければ読む）。区画の表も、区画ごとにこれを使う
   * @param {string[]} keys
   * @return {{ columns: GssdbColumn[], ranges: string[] }}
   */
  columnRanges_(keys) {
    const layout = this.layout_();
    const columns = keys.map((key) => {
      const col = this.columns_.find((c) => c.key === key);
      if (!col || !(key in layout)) throw new Error(`項目「${key}」は表「${this.def.sheetName}」にありません。`);
      return col;
    });
    const ranges = [...columns, this.deletedColumn_].map((col) => {
      const letter = gssdbColumnLetter_(layout[col.key] + 1);
      return this.rangeName_(`${letter}2:${letter}`);
    });
    return { columns, ranges };
  }

  /**
   * columnRanges_ の範囲を読んだ値 → レコード（空の行と削除の行は飛ばす）
   * @param {GssdbColumn[]} columns
   * @param {any[][][]} got
   * @return {GssdbRecord[]}
   */
  recordsFromColumns_(columns, got) {
    const started = Date.now();
    const deletedCells = got[columns.length];
    const rows = Math.max(0, ...got.slice(0, columns.length).map((values) => values.length));
    const records = [];
    for (let i = 0; i < rows; i++) {
      if (this.isDeletedCell_((deletedCells[i] || [])[0])) continue;
      const cells = got.slice(0, columns.length).map((values) => (values[i] || [])[0]);
      if (cells.every((v) => v === "" || v === null || v === undefined)) continue;
      /** @type {GssdbRecord} */
      const record = this.placeOf_(i + 2);
      columns.forEach((col, k) => {
        record[col.key] = gssdb_fromCell_(col, cells[k]);
      });
      records.push(record);
    }
    gssdb_addStats_({ convertMs: Date.now() - started });
    return records;
  }

  /**
   * gssdbWriteBatch_ の 1 つの表の分（spreadsheets.batchUpdate のリクエスト）を作る。書くのは gssdbWriteBatch_。
   * 版は、この実行の中で読んだ内容と比べる（全部を読んでいなければ、全部を読む）。1 行でも違えば conflict を返す（何も作らない）。
   * 索引のある表は、全部は読まず、この実行の中で読んでいない行だけを、索引で読んで比べる。追加の ID がすでにあるかは、
   * 最後の行まで読んでいれば（readRange など）読んだ行の中で、いなければ索引で確かめる。
   * @param {{ [key: string]: any }[]} inserts
   * @param {{ id: string|number, changes: { [key: string]: any }, expectedVersion?: number }[]} updates
   * @param {string} user
   * @param {Date} now
   * @return {GssdbBatchPlan}
   */
  batchPlan_(inserts, updates, user, now) {
    if (this.indexes_.length) {
      gssdb_readForBatch_(this, [this], inserts, updates);
    } else if (!this.records_) {
      gssdbLoad_([this]);
    }
    const layout = this.layout_();
    this.assertFirstHeader_(layout);
    const byId = this.records_ ? new Map(this.records_.map((r) => [String(r.id), r])) : this.seen_;
    for (const u of updates) {
      const current = byId.get(String(u.id));
      if (!current) {
        throw new GssdbError("対象の行が見つかりません（ID が変わりました）。再読み込みしてください。");
      }
      if (u.expectedVersion !== undefined && u.expectedVersion !== null && current.version !== u.expectedVersion) {
        return { ok: false, conflict: true, record: current };
      }
    }
    const sheetId = this.sheet_().getSheetId();
    /** @type {any[]} */
    const requests = [];
    /** @type {GssdbIndexItem[]} */
    const moves = [];
    const updated = updates.map((u) => {
      const current = byId.get(String(u.id));
      const row = this.toRow_(this.nextRecord_(current, u.changes, user, layout, now), layout);
      requests.push(...gssdb_updateCellsRequests_(this, sheetId, layout, current._row, row));
      const record = this.fromApiRow_(row, layout, current._row);
      moves.push(...gssdb_indexMoves_(this, current, record, current._row));
      return record;
    });
    gssdb_assertNotDeleted_(this, inserts);
    const inserted = inserts.map((r) => {
      if (byId.has(String(r.id)) || this.deletedIds_.has(String(r.id))) throw new Error(`gssdbWriteBatch_: ID「${r.id}」はすでにあります。`);
      return this.batchInsertRecord_(r, user, now);
    });
    if (inserted.length) {
      requests.push(gssdb_appendCellsRequest_(sheetId, inserted.map((r) => this.toRow_(r, layout))));
    }
    const before = this.lastRow_;
    return { ok: true, requests, moves, spreadsheetIds: [this.spreadsheetId_()], tables: [this], inserted, updated,
      done: () => {
        this.records_ = null;
        this.lastRow_ = null;
        if (inserted.length) gssdb_flushIfLong_(this, before, before + inserted.length);
      } };
  }

  /**
   * gssdbWriteBatch_ で足す行（版 1 にして onInsert の値を重ね、書いて読み直したときと同じ形にする。_row は無い）
   * @param {{ [key: string]: any }} record
   * @param {string} user
   * @param {Date} now
   * @return {GssdbRecord}
   */
  batchInsertRecord_(record, user, now) {
    const layout = this.layout_();
    const full = this.insertRecord_({ ...record, version: 1, [GSSDB_DELETED_KEY]: false }, { user: user || "", now });
    const { _row, ...rest } = this.fromApiRow_(this.toRow_(full, layout), layout, undefined);
    return rest;
  }

  /**
   * ID の行を読み直し、版を比べて 1 行を書く（update・deleteById）。
   * rowHint の行の ID が合い、削除の行でなければ、その行を使う。そうでなければ ID 列から探す（削除の行は選ばない）。
   * 索引の列の値が変わるなら、spreadsheets.batchUpdate で、行と索引を 1 回で書く（スクリプトのロックの中で呼ぶこと。gssdb_withIndexLock_）。
   * @param {string|number} id
   * @param {(current: GssdbRecord, layout: { [key: string]: any }) => GssdbRecord} makeNext 読み直した行 → 書く行（版を比べたあとに呼ぶ）
   * @param {{ expectedVersion?: number, rowHint?: number, preload?: GssdbPreload[], guard?: (current: GssdbRecord) => void }} options
   * @param {string} notFoundMessage 行が無いときの GssdbError のメッセージ
   * @return {{ ok: true, record: GssdbRecord, conflict?: undefined } | { ok: false, conflict: true, record: GssdbRecord }}
   */
  writeOne_(id, makeNext, { expectedVersion, rowHint, preload = [], guard }, notFoundMessage) {
    let row = null;
    let values = null;
    if (Number.isInteger(rowHint) && rowHint >= 2) {
      const got = this.readHintRows_([rowHint], preload);
      const cells = got ? got[0][0] || [] : [];
      if (got && this.isLiveRowOf_(cells, this.layoutCache_, id)) {
        row = rowHint;
        values = cells;
      }
    }
    if (!row && this.canFindById_()) {
      const near = this.findNear_([id], preload)[0];
      if (near && near.deleted) {
        throw new GssdbError(notFoundMessage);
      }
      if (near) {
        row = near.row;
        values = near.cells;
      }
    }
    const layout = this.layout_();
    if (!row) {
      row = this.findRows_(layout, [id])[0];
      if (!row) {
        throw new GssdbError(notFoundMessage);
      }
      values = this.readMore_([this.rangeName_(`${row}:${row}`)], preload)[0][0] || [];
    }
    // 定義の列の間に人が足した列があっても消さないよう、元の値に重ねて書く
    const base = gssdb_padRow_(values, layout._dataWidth).slice(0, layout._dataWidth);
    const current = this.fromApiRow_(base, layout, row);
    if (guard) {
      this.ensureLoaded_(preload);
      guard({ ...current });
    }
    if (expectedVersion !== undefined && expectedVersion !== null && current.version !== expectedVersion) {
      return { ok: false, conflict: true, record: current };
    }
    const out = this.toRow_(makeNext(current, layout), layout, base);
    const record = this.fromApiRow_(out, layout, row);
    const moves = gssdb_indexMoves_(this, current, record, row);
    if (moves.length) {
      this.writeRowsWithIndex_("update", [{ row, out }], moves);
    } else {
      gssdb_callSheetsApi_([this], () => Sheets.Spreadsheets.Values.update(
        { values: [out] }, this.spreadsheetId_(), this.rangeName_(`A${row}:${gssdbColumnLetter_(layout._dataWidth)}${row}`),
        { valueInputOption: "RAW" }));
    }
    return { ok: true, record };
  }

  /**
   * rowHint の行を読む（readMore_）。行がシートの行数より下なら、null（外れた rowHint として ID 列から探す）
   * @param {number[]} rows
   * @param {GssdbPreload[]} preload
   * @return {any[][][]|null}
   */
  readHintRows_(rows, preload) {
    try {
      return this.readMore_(rows.map((r) => this.rangeName_(`${r}:${r}`)), preload);
    } catch (e) {
      // Sheets API は、シートの行数より下の範囲を 1 つでも含むと、リクエスト全体を失敗にする
      if (!gssdb_isGridLimitError_(e)) throw e;
      return null;
    }
  }

  /**
   * 行と、索引に足す項目を、spreadsheets.batchUpdate 1 回で書く（updateCells で定義の列だけ。索引のページを読む 1 回が増える）
   * @param {string} caller エラーのメッセージに出す名前
   * @param {{ row: number, out: any[] }[]} rows
   * @param {GssdbIndexItem[]} moves
   */
  writeRowsWithIndex_(caller, rows, moves) {
    const indexRequests = gssdb_moveRequests_(moves);
    const layout = this.layout_();
    const sheetId = this.sheet_().getSheetId();
    const requests = rows.flatMap(({ row, out }) => gssdb_updateCellsRequests_(this, sheetId, layout, row, out));
    gssdb_batchUpdate_(caller, [this], [this.spreadsheetId_()], [...requests, ...indexRequests]);
  }

  /**
   * Sheets API で読んだ行（cells）が、ID が id の、削除でない行か
   * @param {any[]} cells
   * @param {{ [key: string]: any }} layout
   * @param {string|number} id
   */
  isLiveRowOf_(cells, layout, id) {
    return String(cells[layout.id] ?? "") === String(id) && !this.isDeletedCell_(cells[layout[GSSDB_DELETED_KEY]]);
  }

  /**
   * 削除の列のセル（Sheets API で読んだ値）が、削除の印か
   * @param {any} cell
   */
  isDeletedCell_(cell) {
    return gssdb_fromCell_(this.deletedColumn_, cell) === true;
  }

  /**
   * 消した行を、この実行の中で読んだ内容から除く（行番号はずれないので、ほかの行はそのまま）
   * @param {GssdbRecord[]} records 消した行（_row と、versioned の表は id）
   */
  forgetLoaded_(records) {
    for (const r of records) {
      if (r.id) this.deletedIds_.add(String(r.id));
    }
    if (this.records_) {
      const rows = new Set(records.map((r) => r._row));
      this.records_ = this.records_.filter((r) => !rows.has(r._row));
    }
  }

  /**
   * シート（SpreadsheetApp）。無ければ GssdbError（DB の準備を案内する）
   * @return {GoogleAppsScript.Spreadsheet.Sheet}
   */
  sheet_() {
    if (!this.sheetCache_) {
      const sheet = this.spreadsheet_.getSheetByName(this.def.sheetName);
      if (!sheet) {
        throw new GssdbError(`シート「${this.def.sheetName}」がありません。${gssdb_prepareHint_(this.dbDef_)}`);
      }
      this.sheetCache_ = sheet;
    }
    return this.sheetCache_;
  }

  /**
   * シートを用意する。無ければ作り、見出しの無い列は右端に足す（既存の列・データには触らない）。
   * シート名・見出しの名前の変更など、前の形からの書き換えはしない（シートの形の変更で行う。upgrade.js）。
   * 日付の列には表示形式を付ける（Sheets API で書く日付は通し番号なので、表示形式が無いと数字に見える）。
   * DB の準備と、区画を作るときにだけ使うので、SpreadsheetApp で書く。
   * @return {{ created: boolean, addedColumns: string[] }}
   */
  ensureSheet_() {
    this.clearCache();
    let sheet = this.spreadsheet_.getSheetByName(this.def.sheetName);
    const created = !sheet;
    if (created) {
      sheet = this.spreadsheet_.insertSheet(this.def.sheetName);
    }
    const lastColumn = sheet.getLastColumn();
    const headers = lastColumn > 0 ? sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(gssdb_normalizeHeader_) : [];
    const missing = this.columns_.filter((c) => !headers.includes(gssdb_normalizeHeader_(c.name)));
    if (missing.length) {
      sheet.getRange(1, headers.length + 1, 1, missing.length).setValues([missing.map((c) => c.name)]);
    }
    const allHeaders = headers.concat(missing.map((c) => gssdb_normalizeHeader_(c.name)));
    const dataRows = sheet.getMaxRows() - 1;
    for (const col of this.columns_) {
      const format = GSSDB_DATE_FORMATS[col.base];
      if (format && dataRows > 0) {
        sheet.getRange(2, allHeaders.indexOf(gssdb_normalizeHeader_(col.name)) + 1, dataRows, 1).setNumberFormat(format);
      }
    }
    sheet.setFrozenRows(1);
    SpreadsheetApp.flush();   // このあと Sheets API で読むので、書いた見出しを反映しておく
    // 区画を作ってすぐに書くとき、見出しを読み直さずに済むように
    this.layoutCache_ = this.layoutFromHeader_(allHeaders);
    return { created, addedColumns: missing.map((c) => c.name) };
  }

  /**
   * A1 表記の範囲（a1 を省くとシート全体）。例: rangeName_("1:1") → "'subtasks'!1:1"
   * @param {string} [a1]
   * @return {string}
   */
  rangeName_(a1) {
    const sheet = gssdbQuoteSheetName_(this.def.sheetName);
    return a1 ? `${sheet}!${a1}` : sheet;
  }

  /** @return {string} */
  spreadsheetId_() {
    if (!this.spreadsheetIdCache_) {
      this.spreadsheetIdCache_ = this.spreadsheet_.getId();
    }
    return this.spreadsheetIdCache_;
  }

  /**
   * ranges（A1 表記）を 1 回のリクエストで読む（範囲ごとの 2 次元配列）
   * @param {string[]} ranges
   * @return {any[][][]}
   */
  batchGet_(ranges) {
    return gssdb_callSheetsApi_([this], () => gssdb_batchGetValues_(this.spreadsheetId_(), ranges), "read");
  }

  /**
   * ranges を読む。preload の表・行（まだ読んでいないもの）も、同じリクエストで読み、その表に入れる
   * （書く前の確かめに要る表を、往復を増やさずに読む。違うスプレッドシートの表は、別のリクエストになる）
   * @param {string[]} ranges
   * @param {GssdbPreload[]} [preload]
   * @return {any[][][]} ranges の範囲ごとの値
   */
  batchGetWith_(ranges, preload = []) {
    return gssdb_batchGetMany_([{ table: this, ranges }], preload)[0];
  }

  /**
   * preload の表・行で、まだ読んでいないものを読む（batchGetWith_ で読めなかったとき）
   * @param {GssdbPreload[]} [preload]
   */
  ensureLoaded_(preload = []) {
    gssdb_loadMissing_(preload.filter((t) => t !== this));
  }

  /**
   * 列の位置（{ key: 列の位置（0 始まり） }）。読んでいなければ見出しの行だけを読む（この実行の中では使い回す）
   * @return {{ [key: string]: any }}
   */
  layout_() {
    if (!this.layoutCache_) {
      this.loadHeader_(this.batchGet_([this.rangeName_("1:1")])[0][0] || []);
    }
    return this.layoutCache_;
  }

  /** 見出しのある、いちばん右の列（行の範囲を読むとき） */
  lastColumn_() {
    return gssdbColumnLetter_(Math.max(this.layout_()._width, 1));
  }

  /** 列の位置が分かっているか（見出しを読んだか） */
  hasLayout_() {
    return !!this.layoutCache_;
  }

  /**
   * 見出しの行（配列）から列の位置を作って使い回す
   * @param {any[]} headerRow
   */
  loadHeader_(headerRow) {
    this.layoutCache_ = this.layoutFromHeader_(headerRow);
  }

  /**
   * 見出しの配列から layout を作る。足りない列があれば GssdbError。
   * _width: 見出しのある列の数（右端の空の列は数えない）。_dataWidth: 定義の列のうち、いちばん右の列までの数（書き込む範囲）。
   * _hasFirstHeader: A 列に見出しがある（追加の位置を Sheets API が正しく決めるために必要。assertFirstHeader_）
   * @param {any[]} headerRow
   * @return {{ [key: string]: any }}
   */
  layoutFromHeader_(headerRow) {
    const headers = headerRow.map(gssdb_normalizeHeader_);
    while (headers.length && headers[headers.length - 1] === "") headers.pop();
    /** @type {{ [key: string]: any }} */
    const layout = { _width: headers.length, _hasFirstHeader: headers.length > 0 && headers[0] !== "" };
    const missing = [];
    for (const col of this.columns_) {
      const index = headers.indexOf(gssdb_normalizeHeader_(col.name));
      if (index < 0) {
        missing.push(col.name);
      } else {
        layout[col.key] = index;
      }
    }
    if (missing.length) {
      throw new GssdbError(`シート「${this.def.sheetName}」に列がありません: ${missing.join("、")}。${gssdb_prepareHint_(this.dbDef_)}`);
    }
    layout._dataWidth = Math.max(...this.columns_.map((c) => layout[c.key])) + 1;
    return layout;
  }

  /**
   * Sheets API で読んだ値（見出しの行を含む 2 次元配列）からレコードを作って、この実行の中で使い回す。
   * 空行と削除の行は飛ばす（削除の行は ID だけ覚える）。
   * @param {any[][]} values 日付は通し番号。行の末尾の空のセルは省かれている
   */
  loadValues_(values) {
    const layout = this.layoutFromHeader_(values[0] || []);
    const rows = values.slice(1);
    const started = Date.now();
    const records = [];
    const deletedIds = new Set();
    rows.forEach((cells, i) => {
      const row = cells || [];
      if (gssdb_isBlankRow_(row)) {
        return;   // 空行は飛ばす
      }
      if (this.isDeletedCell_(row[layout[GSSDB_DELETED_KEY]])) {
        const id = String(row[layout.id] ?? "");
        if ("id" in layout && id) deletedIds.add(id);
        return;
      }
      records.push(this.fromApiRow_(row, layout, i + 2));
    });
    this.layoutCache_ = layout;
    this.records_ = records;
    this.deletedIds_ = deletedIds;
    this.lastRow_ = rows.length + 1;   // Sheets API は末尾の空行を返さない
    gssdb_addStats_({ convertMs: Date.now() - started });
  }

  /** この実行の中で、全部の行を読んだか（索引・readBy で一部だけを読んだときは false） */
  isLoaded_() {
    return !!this.records_;
  }

  /**
   * ranges を読む。見出し（読んでいなければ）・preload の表（読んでいなければ）も同じ 1 回で読む（何も読むものが無ければ呼ばない）
   * @param {string[]} ranges
   * @param {GssdbPreload[]} [preload]
   * @return {any[][][]} ranges の範囲ごとの値
   */
  readMore_(ranges, preload = []) {
    const needHeader = !this.hasLayout_();
    const got = this.batchGetWith_([...(needHeader ? [this.rangeName_("1:1")] : []), ...ranges], preload);
    if (needHeader) this.loadHeader_((got[0] || [])[0] || []);
    return got.slice(needHeader ? 1 : 0);
  }

  // ---------- 索引（索引のある表だけ） ----------

  /**
   * 索引のシートの名前（A1 表記の範囲に使う）。索引のシートが無ければ GssdbError
   * @return {string}
   */
  indexRangeName_() {
    this.indexSheet_();
    return gssdbQuoteSheetName_(gssdb_indexSheetName_(this.dbDef_));
  }

  /**
   * 索引のシート（SpreadsheetApp。データのシートと同じスプレッドシート）。無ければ GssdbError（DB の準備を案内する）
   * @return {GoogleAppsScript.Spreadsheet.Sheet}
   */
  indexSheet_() {
    if (!this.indexSheetCache_) {
      const name = gssdb_indexSheetName_(this.dbDef_);
      const sheet = this.spreadsheet_.getSheetByName(name);
      if (!sheet) {
        throw new GssdbError(`索引のシート「${name}」がありません。${gssdb_prepareHint_(this.dbDef_)}`);
      }
      this.indexSheetCache_ = sheet;
    }
    return this.indexSheetCache_;
  }

  /**
   * 索引の作り直し: この表の全部の行（削除の行を含む）から索引を作る（スクリプトのロックの中で。索引のシートは、先に空にしておく）
   * @return {string} 結果の行
   */
  rebuildIndex_() {
    return gssdbWithScriptLock_(() => {
      this.clearCache();
      return gssdb_buildIndex_(this);
    });
  }

  /**
   * rows を表の末尾に追加し、書いた最初の行番号を返す
   * @param {any[][]} rows
   * @return {number}
   */
  append_(rows) {
    const response = gssdb_callSheetsApi_([this], () => Sheets.Spreadsheets.Values.append(
      { values: rows }, this.spreadsheetId_(), this.rangeName_("A1"),
      { valueInputOption: "RAW", insertDataOption: "OVERWRITE" }));
    const updatedRange = (response.updates && response.updates.updatedRange) || "";
    const m = /!([A-Z]+)(\d+)(?::[A-Z]+\d+)?$/.exec(updatedRange);
    if (!m || m[1] !== "A" || Number(m[2]) < 2) {
      throw new Error(`シート「${this.def.sheetName}」の追加の位置が想定と違います（${updatedRange}）。1 行目の見出しを確かめてください。`);
    }
    return Number(m[2]);
  }

  /**
   * 追加の位置は A 列から並ぶ表として決まるので、A 列に見出しが無ければ書く前に止める
   * @param {{ [key: string]: any }} layout
   */
  assertFirstHeader_(layout) {
    if (!layout._hasFirstHeader) {
      throw new GssdbError(`シート「${this.def.sheetName}」の A 列（1 行目）に見出しがありません。表の列は A 列から並べてください。`);
    }
  }

  /**
   * 更新後のレコード（版を上げ、onUpdate の値を重ねる）。changes の変えられない項目・定義に無い項目は Error
   * @param {GssdbRecord} current
   * @param {{ [key: string]: any }} changes
   * @param {string|undefined} user
   * @param {{ [key: string]: any }} layout
   * @param {Date} [now] onUpdate に渡す時刻（省くと今）
   * @return {GssdbRecord}
   */
  nextRecord_(current, changes, user, layout, now = new Date()) {
    const next = { ...current };
    for (const [key, value] of Object.entries(changes)) {
      if (this.fixedKeys_.has(key) || !(key in layout) || key.startsWith("_")) {
        throw new Error(`項目「${key}」は更新できません。`);
      }
      next[key] = value;
    }
    next.version = (current.version || 0) + 1;
    return { ...next, ...this.hookValues_("onUpdate", [{ ...next }, { ...current }, { user: user || "", now }]) };
  }

  /**
   * 足すレコードに、onInsert の値を重ねる
   * @param {{ [key: string]: any }} record ID・版を付けたもの
   * @param {GssdbHookContext} ctx
   * @return {{ [key: string]: any }}
   */
  insertRecord_(record, ctx) {
    return { ...record, ...this.hookValues_("onInsert", [{ ...record }, ctx]) };
  }

  /**
   * 行を消すときに書く値（削除の列を true、版 +1 と、onDelete の値。gssdbDeleteRecords_・deleteById）
   * @param {GssdbRecord} current
   * @param {string|undefined} user
   * @param {Date} now
   * @return {{ [key: string]: any }}
   */
  deleteChanges_(current, user, now) {
    return { ...this.hookValues_("onDelete", [{ ...current }, { user: user || "", now }]),
      [GSSDB_DELETED_KEY]: true, version: (current.version || 0) + 1 };
  }

  /**
   * 定義の onInsert・onUpdate・onDelete を呼び、返した値（定義に無ければ空）。書けない列を返したら Error
   * @param {"onInsert"|"onUpdate"|"onDelete"} name
   * @param {any[]} args
   * @return {{ [key: string]: any }}
   */
  hookValues_(name, args) {
    const hook = /** @type {((...args: any[]) => GssdbHookResult) | undefined} */ (this.def[name]);
    if (!hook) return {};
    const values = hook(...args) || {};
    for (const key of Object.keys(values)) {
      if (GSSDB_VERSIONED_KEYS.includes(key) || key === GSSDB_DELETED_KEY || !this.columns_.some((c) => c.key === key)) {
        throw new Error(`表「${this.def.sheetName}」: ${name} が返した項目「${key}」は書けません（ID・版・削除の列と、定義に無い列は書けない）。`);
      }
    }
    return values;
  }

  /**
   * この実行の中で読んだレコードがあれば、書いた内容に差し替える
   * @param {GssdbRecord} record
   */
  replaceLoaded_(record) {
    if (this.records_) {
      const index = this.records_.findIndex((r) => r.id === record.id);
      if (index >= 0) this.records_[index] = record;
    }
  }

  /**
   * 書いた行を、この実行の中で読んだ内容に反映する（削除の列を true にした行は除く）
   * @param {GssdbRecord} record
   */
  settleLoaded_(record) {
    if (record[GSSDB_DELETED_KEY] === true) {
      this.forgetLoaded_([record]);
    } else {
      this.replaceLoaded_(record);
    }
  }

  /**
   * ID 列と削除の列を 1 回で読んで、ID ごとの行番号を返す（ids と同じ順。無ければ null）。
   * 削除の行は選ばない。削除でない同じ ID の行が複数あれば上の行
   * @param {{ [key: string]: any }} layout
   * @param {(string|number)[]} ids
   * @return {(number|null)[]}
   */
  findRows_(layout, ids) {
    if (!("id" in layout) || !ids.some((id) => id)) {
      return ids.map(() => null);
    }
    return this.rowsFromIdColumns_(this.batchGet_(this.idColumnRanges_(layout)), ids);
  }

  /**
   * ID 列と削除の列の範囲（findRows_。区画の表は、全部の区画のこの範囲を 1 回で読む）
   * @param {{ [key: string]: any }} layout
   * @return {string[]}
   */
  idColumnRanges_(layout) {
    const letter = gssdbColumnLetter_(layout.id + 1);
    const deletedLetter = gssdbColumnLetter_(layout[GSSDB_DELETED_KEY] + 1);
    return [this.rangeName_(`${letter}2:${letter}`), this.rangeName_(`${deletedLetter}2:${deletedLetter}`)];
  }

  /**
   * idColumnRanges_ を読んだ値から、ID ごとの行番号（ids と同じ順。無ければ null。削除の行は選ばない。同じ ID は上の行）
   * @param {any[][][]} got
   * @param {(string|number)[]} ids
   * @return {(number|null)[]}
   */
  rowsFromIdColumns_([column, deleted], ids) {
    const rowOf = new Map();
    column.forEach((v, i) => {
      const id = String((v || [])[0] ?? "");
      if (id && !rowOf.has(id) && !this.isDeletedCell_((deleted[i] || [])[0])) rowOf.set(id, i + 2);
    });
    return ids.map((id) => (id ? rowOf.get(String(id)) ?? null : null));
  }

  /**
   * Sheets API の 1 行（日付は通し番号、末尾の空のセルは省かれている）→ レコード
   * @param {any[]} row
   * @param {{ [key: string]: any }} layout
   * @param {number|undefined} rowNo
   * @return {GssdbRecord}
   */
  fromApiRow_(row, layout, rowNo) {
    const cells = gssdb_padRow_(row, layout._width);
    const record = this.placeOf_(rowNo);
    for (const col of this.columns_) {
      record[col.key] = gssdb_fromCell_(col, cells[layout[col.key]]);
    }
    return record;
  }

  /**
   * レコードの場所の手がかり（_row と、区画なら _partition）だけのレコード
   * @param {number|undefined} rowNo
   * @return {GssdbRecord}
   */
  placeOf_(rowNo) {
    return this.partitionKey_ === null ? { _row: rowNo } : { _row: rowNo, _partition: this.partitionKey_ };
  }

  /**
   * レコードを、Sheets API で書く 1 行の配列（定義の列のいちばん右まで。日付は通し番号）にする。
   * base（元の行の値）があれば、定義に無い列はその値を残す
   * @param {{ [key: string]: any }} record
   * @param {{ [key: string]: any }} layout
   * @param {any[]} [base]
   * @return {any[]}
   */
  toRow_(record, layout, base) {
    const row = base ? [...base] : new Array(layout._dataWidth).fill("");
    for (const col of this.columns_) {
      row[layout[col.key]] = gssdb_toCell_(col, record[col.key]);
    }
    return row;
  }
}

/**
 * 足す行に削除の印があれば Error（消した行は足さない。移行で消した行も移すときは replaceAll）
 * @param {{ def: GssdbTableDef }} table
 * @param {{ [key: string]: any }[]} records
 */
function gssdb_assertNotDeleted_(table, records) {
  if (records.some((r) => r[GSSDB_DELETED_KEY] === true)) {
    throw new Error(`表「${table.def.sheetName}」: 削除の列（${GSSDB_DELETED_KEY}）が true の行は足せません。`);
  }
}

/**
 * セルがすべて空の行か
 * @param {any[]} row
 */
function gssdb_isBlankRow_(row) {
  return row.every((v) => v === "" || v === null);
}

/**
 * 索引のある表の gssdbWriteBatch_ の前に、この実行の中で読んでいない行を、索引で読む（版を比べる・追加の ID がすでにあるかを確かめるため）
 * @param {GssdbAnyTable} table
 * @param {GssdbTable[]} leaves 区画の表なら、すべての区画
 * @param {{ [key: string]: any }[]} inserts
 * @param {{ id: string|number }[]} updates
 */
function gssdb_readForBatch_(table, leaves, inserts, updates) {
  const unknown = (/** @type {{ [key: string]: any }[]} */ items) => items.filter(({ id }) => !leaves.some((leaf) => leaf.known_(id)));
  // 最後の行まで読んだ表があれば、追加の ID は読んだ行の中で確かめる（送り直しの行は、最後のほうにある）
  const newIds = leaves.some((leaf) => leaf.lastRow_ !== null) ? [] : unknown(inserts);
  const missing = unknown(updates);
  if (newIds.length) {
    const { sure } = gssdb_findByIds_([...missing, ...newIds].map(({ id }) => ({ id, tables: leaves })));
    if (!sure) gssdbLoad_([table]);
  }
  const rest = unknown(updates);
  if (rest.length) table.findRecords_(rest.map(({ id }) => ({ id })));
}

/**
 * readRange で読める列か（無い列・範囲で読めない型は Error）
 * @param {{ def: GssdbTableDef, columns_: GssdbColumn[] }} table
 * @param {string} column
 */
function gssdb_assertRangeColumn_(table, column) {
  const col = table.columns_.find((c) => c.key === column);
  if (!col) throw new Error(`項目「${column}」は表「${table.def.sheetName}」にありません。`);
  if (!GSSDB_RANGE_TYPES.includes(col.base)) {
    throw new Error(`readRange: 項目「${column}」（型 ${col.type}）は範囲で読めません（数値・日付・日時・文字の列だけ）。`);
  }
}

/**
 * records のうち、column の値が from 以上・to 未満の行のコピーを、値の順（同じ値は records の順）に返す（値が空の行は入らない）
 * @param {GssdbRecord[]} records
 * @param {string} column
 * @param {any} from
 * @param {any} to
 * @return {GssdbRecord[]}
 */
function gssdb_pickRange_(records, column, from, to) {
  const hasFrom = from !== undefined && from !== null;
  const hasTo = to !== undefined && to !== null;
  const inRange = records.filter((r) => {
    const value = r[column];
    if (value === null || value === undefined) return false;
    return (!hasFrom || gssdb_compareValues_(value, from) >= 0) && (!hasTo || gssdb_compareValues_(value, to) < 0);
  });
  // sort は同じ値の並びを変えない（V8）ので、同じ値は records の順のまま
  return inRange.sort((a, b) => gssdb_compareValues_(a[column], b[column])).map((r) => ({ ...r }));
}
