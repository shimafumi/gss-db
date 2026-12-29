/**
 * 定義から表を開く入口と、既定のスプレッドシート。
 *
 * 使う側は、定義（GssdbDef）を 1 つ持ち、表を使うたびに gssdbOpen_ で開く（1 回の実行の中で、読んだ内容を使い回す）。
 * 定義はトップレベルに値だけで書く。ほかのファイルの関数は、定義の中の関数（例: fromCell・upgrades）から呼ぶ
 * （GAS はファイルを順に読み込むので、トップレベルでほかのファイルのものを使うと、順番によっては動かない）。
 */

/**
 * 型のチェック用（npm run typecheck）
 * @typedef {{ key: string, name: string, label?: string, type: string }} GssdbColumnDef
 *   key: コードで使う名前。name: 1 行目の見出し。type: 組み込みの型か、定義の columnTypes の名前
 * @typedef {GssdbColumnDef & { base: string, fromCell: ((value: any) => any) | null }} GssdbColumn 型を解いた列（cells.js）
 * @typedef {{ column: string, key: (value: any) => string }} GssdbPartitionDef
 *   区画（partitionedTable.js）。column: 区画を決める列の key。key: その列の値（空でない）→ 区画のキー（空でない文字列）。
 *   column はどの型の列でもよい（boolean の列は、空の値を false として key に渡す）。
 *   readRange で区画を絞れるのは、key が値の並びを保つ（値が大きいほど、キーも文字の順で後ろ）ときだけ（守るのは使う側）。
 *   値を 1 つ指定する readBy は、値の並びに頼らない
 * @typedef {{ column: string }} GssdbIndexDef
 *   索引（indexSheet.js）。column: readRange・readBy で引く列の key（数値・日付・日時・文字の列）
 * @typedef {{ user: string, now: Date }} GssdbHookContext
 *   onInsert・onUpdate・onDelete に渡すもの。user: 書き込みに渡した user（無ければ ""）。now: その書き込みの時刻（1 回の呼び出しの中は同じ）
 * @typedef {{ [key: string]: any } | null | undefined | void} GssdbHookResult
 *   書く行に重ねる値（列の key ごと）。id・version・削除の列・定義に無い列は Error。fixedKeys の列も書ける
 * @typedef {{ sheetName: string, versioned: boolean, system?: GssdbSystemDef, cached?: boolean, partition?: GssdbPartitionDef, indexes?: GssdbIndexDef[],
 *   columns: GssdbColumnDef[],
 *   onInsert?: (record: { [key: string]: any }, ctx: GssdbHookContext) => GssdbHookResult,
 *   onUpdate?: (next: GssdbRecord, current: GssdbRecord, ctx: GssdbHookContext) => GssdbHookResult,
 *   onDelete?: (current: GssdbRecord, ctx: GssdbHookContext) => GssdbHookResult,
 *   [extra: string]: any }} GssdbTableDef
 *   columns: 使う側の列だけ。gss-db が使うシステムの列（ID・版・削除の列）は書かない（書くと Error。ADR 0016）。
 *   system: システムの列の見出しと、ID の付け方（systemColumns.js。省くと既定）。どの表も削除の列を持つ（行は消さず、この列を true にする。ADR 0005）。
 *   versioned: true の表は、ID・版の列を持ち、版を比べて更新する。
 *   onInsert・onUpdate・onDelete: versioned の表だけ。行を足す・更新する・消すときに呼び、返した値を書く行に重ねる
 *   （作成日時・更新者のような列は、使う側がここで入れる。ADR 0012）。
 *   onInsert は insertMany・replaceAll・gssdbWriteBatch_ の追加で、ID・版を付けたレコードを受け取る。
 *   onUpdate は update・updateMany・gssdbWriteBatch_ の更新（削除の列を true にする更新・区画を移る更新も）で、
 *   変更を重ねて版を上げたレコードと、読み直した行を受け取る。
 *   onDelete は deleteById・gssdbDeleteRecords_ で、消す行を受け取る（区画を移る更新の、前の区画の行では呼ばない）。
 *   cached: CacheService に置くか（versioned でない表だけ。省くと置く。false で外す。versioned の表に true は Error。cache.js・ADR 0010）。
 *   partition: 書くと、区画のキーごとのシート（「sheetName_キー」）に分ける（versioned の表だけ。ADR 0006）。
 *   indexes: 列ごとの索引（いくつでも。versioned の表だけ）。readRange・readBy・ID で探すときに、要る行だけを読む（ADR 0022）。
 *   変えたら DB の準備を実行する。partition と両方を書くと、区画ごとに索引を持つ。
 *   ほかの項目は使う側が自由に持ってよい
 * @typedef {{ like?: string, fromCell?: (value: any) => any }} GssdbColumnType 使う側の列の型（cells.js）
 * @typedef {{ sheetsOf: (sheetName: string) => GoogleAppsScript.Spreadsheet.Sheet[],
 *   renameTable: (from: string, to: string) => string[],
 *   createTable: (tableDef: GssdbTableDef, rows?: { [key: string]: any }[]) => string[] }} GssdbUpgradeContext
 *   変更処理に渡すもの。sheetsOf: 表のシート。区画の表は、目録にある全部の区画のシート。その変更の時点のシート名を渡す
 *   （今の定義の tables のキーも渡せるが、あとの処理でシート名を変えると、新しいスプレッドシートで引けなくなる）。
 *   renameTable: 表のシート名を from から to に変える（区画の表は、目録と、全部の区画のシート「from_キー」→「to_キー」も。
 *   索引の行も直す）。結果に出す行を返す。
 *   createTable: 表を足し、空なら初期値を書く。tableDef は、その変更の時点の形を処理の中に書く。結果に出す行を返す
 * @typedef {{ id: string, description: string,
 *   run: (spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet, ctx: GssdbUpgradeContext) => (string[]|void) }} GssdbUpgrade
 *   シートの形の変更（upgrade.js）。run は今あるシートを書き換え、結果に出す行を返してよい。失敗したら例外を投げる
 * @typedef {{ upgradeId?: string, tables?: { [key: string]: GssdbTableDef }, defaults?: { [key: string]: { [key: string]: any }[] } }} GssdbBaseline
 *   新しいスプレッドシートを作り始める形（baseline.js）。ここから upgrades を順に当てる。
 *   upgradeId: この形に含む、最後の変更処理の id（含むものが無ければ省く）。
 *   tables: 表の形（定義の tables の、その時点の写し。基準より後の upgrades が無ければ省いてよく、今の tables を使う）。
 *   defaults: 表ごとの初期値（キーは基準の tables と同じ）
 * @typedef {{
 *   tables: { [key: string]: GssdbTableDef },
 *   baseline?: GssdbBaseline,
 *   columnTypes?: { [type: string]: GssdbColumnType },
 *   fixedKeys?: string[],
 *   upgrades?: () => GssdbUpgrade[],
 *   upgradeSheetName?: string,
 *   catalogSheetName?: string,
 *   indexSheetName?: string,
 *   sequenceSheetName?: string,
 *   currentUser?: () => string,
 *   adminFunctions?: { prepareDb?: string, rebuildIndexes?: string },
 *   cache?: { prefix?: string, enabled?: () => boolean },
 * }} GssdbDef
 *   tables: 表（キーは使う側の名前）。変更の記録のシートか、最初の表のシートがあるかで、新しいスプレッドシートかを決める（setup.js）。
 *   fixedKeys: update などの changes で変えられない列（ID・版のほかに。作成日時・作成者のような列や、削除の列を変えさせないときに書く。
 *   onUpdate などが返す値は、ここに書いた列も書ける）。
 *   baseline: 新しいスプレッドシートを作り始める形と初期値。
 *   upgrades: シートの形とデータの変更の一覧（実行する順）。upgradeSheetName: 実行した変更を記録する隠しシート（既定「_gssdb_upgrades」）。
 *   catalogSheetName: 区画の目録の隠しシート（既定「_gssdb_catalog」。区画の表があるときだけ作る。catalog.js）。
 *   indexSheetName: 索引の隠しシート（既定「_gssdb_index」。索引のある表があるときだけ作る。indexSheet.js）。
 *   sequenceSheetName: 連番の採番の記録の隠しシート（既定「_gssdb_sequences」。連番の表があるときだけ作る。sequence.js）。
 *   currentUser: 変更を実行した人の名前（既定はメールアドレスの @ より前）。
 *   adminFunctions: 管理者が実行する、使う側の関数・メニューの名前。エラー・警告の案内の文に出す（既定は gss-db の関数の名前）。
 *   prepareDb: gssdbPrepareDb_ を呼ぶもの。rebuildIndexes: gssdbRebuildIndexes_ を呼ぶもの。
 *   cache: マスタのキャッシュ（prefix: キャッシュのキーの先頭。enabled: false を返すとキャッシュを使わない）
 * @typedef {{ [key: string]: any, _row?: number, _partition?: string }} GssdbRecord
 *   レコード。列の key ごとの値（空は null）。_row はシートの行番号（場所の手がかり。保存には使わない）。
 *   _partition は、区画の表の行がある区画のキー（場所の手がかり。update などの partitionHint に渡す。区画の無い表には無い）
 * @typedef {GssdbTable | GssdbPartitionedTable} GssdbAnyTable 表（1 つのシートの表か、区画の表。公開メソッドは同じ）
 * @typedef {{ table: GssdbAnyTable, by?: { [key: string]: any }, column?: string, value?: any }} GssdbLoadBy
 *   by: 列の key → 値（readBy の条件と同じ）。{ table, column, value } は { table, by: { [column]: value } } と同じ
 * @typedef {GssdbAnyTable | GssdbLoadBy} GssdbLoadItem
 *   gssdbLoad_ に渡すもの。表なら全部を読む。{ table, by } なら、readBy がその条件で読むものだけを読む
 * @typedef {{ [key: string]: GssdbAnyTable }} GssdbTables gssdbOpen_ の結果（キーは定義の tables と同じ）
 */

/** versioned の表だけが持つシステムの列の key（更新でも変えられない） */
const GSSDB_VERSIONED_KEYS = Object.freeze(["id", "version"]);

/** どの表も持つシステムの列（削除の列）の key（true の行は読み込みに出てこない。更新で true にすれば消える） */
const GSSDB_DELETED_KEY = "deleted";

/**
 * 検証の間だけ既定のスプレッドシートを差し替える（gssdbWithSpreadsheet_。ふだんは null）
 * @type {{ spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet|null }}
 */
const gssdb_target_ = { spreadsheet: null };

/**
 * 定義の表ごとの GssdbTable（区画の表は GssdbPartitionedTable。キーは定義の tables と同じ）。
 * 呼ぶたびに新しく作る（読んだ内容・目録は、その実行の中だけ使い回す）
 * @param {GssdbDef} def
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [spreadsheet] 省くと、既定のスプレッドシート（gssdbCurrentSpreadsheet_）
 * @return {GssdbTables}
 */
function gssdbOpen_(def, spreadsheet) {
  const ss = spreadsheet || gssdbCurrentSpreadsheet_();
  const catalog = gssdb_newCatalog_(ss, def);
  return Object.fromEntries(Object.entries(def.tables).map(([key, tableDef]) => [key,
    tableDef.partition ? new GssdbPartitionedTable(ss, tableDef, def, catalog) : new GssdbTable(ss, tableDef, def)]));
}

/**
 * 既定のスプレッドシート（スクリプトが紐づくもの。gssdbWithSpreadsheet_ の中は、そこで渡したもの）。
 * 使う側は SpreadsheetApp.getActiveSpreadsheet() を直接使わず、これを使う（検証が本物のデータに書かないように）
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function gssdbCurrentSpreadsheet_() {
  return gssdb_target_.spreadsheet || SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * fn の間だけ、既定のスプレッドシートを spreadsheet にする（本物の GAS での検証で、一時的なスプレッドシートを使うため）。
 * 終わったら（失敗しても）元に戻す
 * @template T
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {() => T} fn
 * @return {T}
 */
function gssdbWithSpreadsheet_(spreadsheet, fn) {
  const saved = gssdb_target_.spreadsheet;
  gssdb_target_.spreadsheet = spreadsheet;
  try {
    return fn();
  } finally {
    gssdb_target_.spreadsheet = saved;
  }
}
