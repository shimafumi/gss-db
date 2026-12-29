/**
 * DB の定義（架空の「備品の貸し出し」アプリ）。
 * トップレベルには値だけを書く（GAS はファイルを順に読み込むので、ほかのファイルの関数はトップレベルで使えない）。
 * columns に書くのは使う側の列だけ。gss-db が使うシステムの列（id・version・deleted）は、既定（見出しは同じ名前、ID は UUID）と
 * 違うときだけ system に書く。
 * シート名・見出しは、RDB に移しやすいよう英語の snake_case にする（見出しは列の key を snake_case にしたもの）。
 */

const LOAN_APP_COMMON_COLUMNS = [
  { key: "createdAt", name: "created_at", type: "datetime" },
  { key: "createdBy", name: "created_by", type: "text" },
  { key: "updatedAt", name: "updated_at", type: "datetime" },
  { key: "updatedBy", name: "updated_by", type: "text" },
];

/** 作成日時・作成者・最終更新日時・最終更新者の入れ方（gss-db は、どの列に何を入れるかを知らない。表ごとに書く） */
const LOAN_APP_STAMPS = {
  onInsert: (record, { user, now }) => ({
    createdAt: record.createdAt || now, createdBy: record.createdBy || user, updatedAt: now, updatedBy: user,
  }),
  onUpdate: (next, current, { user, now }) => ({ updatedAt: now, updatedBy: user }),
  onDelete: (current, { user, now }) => ({ updatedAt: now, updatedBy: user }),
};

/** 新しいスプレッドシートに入れる区分。今あるスプレッドシートの区分を足す・変える・消すときは、ここではなく LOAN_APP_UPGRADES に書く */
const LOAN_APP_DEFAULTS = {
  CATEGORY: [
    { name: "PC", active: true, sortOrder: 1 },
    { name: "周辺機器", active: true, sortOrder: 2 },
    { name: "撮影機材", active: true, sortOrder: 3 },
  ],
};

const LOAN_APP_DB = {
  tables: {
    ITEM: {
      sheetName: "items",
      versioned: true,
      ...LOAN_APP_STAMPS,
      columns: [
        { key: "name", name: "name", type: "text" },
        { key: "category", name: "category", type: "text" },
        { key: "holder", name: "holder", type: "text" },
        { key: "dueDate", name: "due_date", type: "date" },
        { key: "note", name: "note", type: "text" },
        ...LOAN_APP_COMMON_COLUMNS,
      ],
    },
    LOAN: {
      sheetName: "loans",
      versioned: true,
      ...LOAN_APP_STAMPS,
      columns: [
        { key: "itemId", name: "item_id", type: "id" },
        { key: "borrower", name: "borrower", type: "text" },
        { key: "lentAt", name: "lent_at", type: "datetime" },
        { key: "dueDate", name: "due_date", type: "date" },
        { key: "returnedAt", name: "returned_at", type: "datetime" },
        ...LOAN_APP_COMMON_COLUMNS,
      ],
    },
    // versioned でない表（マスタ）は、既定で CacheService に置く
    CATEGORY: {
      sheetName: "categories",
      versioned: false,
      columns: [
        { key: "name", name: "name", type: "text" },
        { key: "active", name: "active", type: "boolean" },
        { key: "sortOrder", name: "sort_order", type: "number" },
        // active が false の区分は、読み込みに出てくるが選べない（システムの列 deleted が true の行は、出てこない）
      ],
    },
  },
  // 作成日時・作成者・最終更新日時・最終更新者は、update の changes では変えさせない（onUpdate などは書ける）
  fixedKeys: ["createdAt", "createdBy", "updatedAt", "updatedBy"],
  // 変更処理を初めて足すときに、その前の表の形を tables に写す（今は変更処理が無いので、上の tables から作る）
  baseline: { defaults: LOAN_APP_DEFAULTS },
  upgrades: () => LOAN_APP_UPGRADES,
  // エラーの案内に出す、管理者の入口の名前（api.js）
  adminFunctions: { prepareDb: "prepareDb", rebuildIndexes: "rebuildIndexes" },
  // アプリごとに prefix を変える（同じスクリプトのキャッシュを、ほかの定義と分けるため）
  cache: { prefix: "equipment-loan:master:v1:" },
};

/** シートの形とデータの変更（今は無い） */
const LOAN_APP_UPGRADES = [];
