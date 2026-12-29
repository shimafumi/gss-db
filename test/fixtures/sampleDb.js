/**
 * テスト用の、使う側の定義（架空の表）。GAS のスクリプトとして、src/ のあとに読み込む（test/helpers/boot.js）。
 * 使う側の書き方の見本も兼ねる: トップレベルには値だけを書き、ほかのファイルの関数は定義の中の関数から呼ぶ。
 * システムの列（ID・版・削除の列）は既定のままなので、system を書かない（ADR 0016）。
 * シート名・見出しは、RDB に移しやすいよう英語の snake_case にする（見出しは列の key を snake_case にしたもの。ADR 0013）。
 */

const SAMPLE_COMMON_COLUMNS = [
  { key: "createdAt", name: "created_at", type: "datetime" },
  { key: "createdBy", name: "created_by", type: "text" },
  { key: "updatedAt", name: "updated_at", type: "datetime" },
  { key: "updatedBy", name: "updated_by", type: "text" },
  { key: "importedRow", name: "imported_row", type: "number" },
];

/** versioned の表の、作成日時・作成者・最終更新日時・最終更新者の入れ方（どの列に何を入れるかは使う側が決める） */
const SAMPLE_STAMPS = {
  onInsert: (record, { user, now }) => ({
    createdAt: record.createdAt || now, createdBy: record.createdBy || user, updatedAt: now, updatedBy: user,
  }),
  onUpdate: (next, current, { user, now }) => ({ updatedAt: now, updatedBy: user }),
  onDelete: (current, { user, now }) => ({ updatedAt: now, updatedBy: user }),
};

const SAMPLE_DB = {
  tables: {
    TASK: {
      sheetName: "tasks",
      versioned: true,
      ...SAMPLE_STAMPS,
      columns: [
        { key: "project", name: "project", type: "text" },
        { key: "title", name: "title", type: "text" },
        { key: "tags", name: "tags", type: "tags" },
        { key: "dueDate", name: "due_date", type: "dueDate" },
        { key: "link", name: "link", type: "url" },
        { key: "note", name: "note", type: "text" },
        { key: "archived", name: "archived", type: "boolean" },
        { key: "sortOrder", name: "sort_order", type: "rank" },
        ...SAMPLE_COMMON_COLUMNS,
      ],
    },
    SUBTASK: {
      sheetName: "subtasks",
      versioned: true,
      ...SAMPLE_STAMPS,
      columns: [
        { key: "taskId", name: "task_id", type: "id" },
        { key: "name", name: "name", type: "text" },
        { key: "pic", name: "pic", type: "text" },
        { key: "progress", name: "progress", type: "number" },
        { key: "status", name: "status", type: "text" },
        { key: "dueDate", name: "due_date", type: "dueDate" },
        { key: "actualHours", name: "actual_hours", type: "number" },
        { key: "actualStart", name: "actual_start", type: "date" },
        { key: "plannedEnd", name: "planned_end", type: "date" },
        { key: "note", name: "note", type: "text" },
        { key: "sortOrder", name: "sort_order", type: "rank" },
        ...SAMPLE_COMMON_COLUMNS,
      ],
    },
    WORK_LOG: {
      sheetName: "work_logs",
      versioned: true,
      ...SAMPLE_STAMPS,
      onDemand: true,   // 使う側が自由に持つ項目（フレームワークは見ない）
      columns: [
        { key: "recorder", name: "recorder", type: "text" },
        { key: "name", name: "name", type: "text" },
        { key: "start", name: "start", type: "datetime" },
        { key: "end", name: "end", type: "datetime" },
        { key: "excluded", name: "excluded", type: "boolean" },
        ...SAMPLE_COMMON_COLUMNS,
      ],
    },
    DAY_NOTE: {
      sheetName: "day_notes",
      versioned: true,
      ...SAMPLE_STAMPS,
      columns: [
        { key: "recorder", name: "recorder", type: "text" },
        { key: "date", name: "date", type: "date" },
        { key: "kind", name: "kind", type: "text" },
        ...SAMPLE_COMMON_COLUMNS,
      ],
    },
    PROJECT: {
      sheetName: "projects",
      versioned: false,
      columns: [
        { key: "name", name: "name", type: "text" },
        { key: "startDate", name: "start_date", type: "date" },
        { key: "endDate", name: "end_date", type: "date" },
        { key: "sortOrder", name: "sort_order", type: "number" },
        // 「使用中」は使う側の列（false でも読み込みに出てくる）。削除の列（true は読み込みに出てこない）とは別
        { key: "active", name: "active", type: "boolean" },
      ],
    },
    PERSON: {
      sheetName: "people",
      versioned: false,
      columns: [
        { key: "person", name: "person", type: "text" },
        { key: "active", name: "active", type: "boolean" },
        { key: "sortOrder", name: "sort_order", type: "number" },
      ],
    },
    STATUS: {
      sheetName: "statuses",
      versioned: false,
      columns: [
        { key: "status", name: "status", type: "text" },
        { key: "active", name: "active", type: "boolean" },
        { key: "sortOrder", name: "sort_order", type: "number" },
      ],
    },
    TEMPLATE: {
      sheetName: "templates",
      versioned: false,
      columns: [
        { key: "template", name: "template", type: "text" },
        { key: "order", name: "order", type: "number" },
        { key: "name", name: "name", type: "text" },
      ],
    },
    // versioned でないが、キャッシュしない表（cached: false）
    NOTICE: {
      sheetName: "notices",
      versioned: false,
      cached: false,
      columns: [
        { key: "text", name: "text", type: "text" },
      ],
    },
  },
  columnTypes: {
    // 並び順: 数値のセル（人が打った数値）は、桁をそろえた文字列にして読む（使う側の型の見本）
    rank: { fromCell: (value) => sampleRankFromCell_(value) },
    dueDate: { like: "date" },
    tags: { like: "text" },
  },
  fixedKeys: ["createdAt", "createdBy", "updatedAt", "updatedBy", "importedRow"],
  upgrades: () => SAMPLE_UPGRADES,
  cache: {
    prefix: "sample:master:v1:",
    enabled: () => PropertiesService.getScriptProperties().getProperty("SAMPLE_CACHE") !== "off",
  },
};

/**
 * 作業記録を、開始の年ごとの区画（シート「work_logs_2026」など）に分けた定義（test/partition.test.js）。ほかの表は SAMPLE_DB と同じ。
 * key は値の並びを保つ（年は 4 桁なので、文字の順と年の順が同じ）
 */
const SAMPLE_PARTITIONED_DB = {
  ...SAMPLE_DB,
  tables: {
    ...SAMPLE_DB.tables,
    WORK_LOG: { ...SAMPLE_DB.tables.WORK_LOG, partition: { column: "start", key: (v) => String(v.getFullYear()) } },
  },
};

/**
 * 3 つの表を、真偽値の列で「ふだん読む行」（active）と「しまった行」（archived）の区画に分けた定義（test/readBy.test.js）。
 * ほかの表は SAMPLE_DB と同じ
 */
const SAMPLE_FLAG_PARTITIONED_DB = {
  ...SAMPLE_DB,
  tables: {
    ...SAMPLE_DB.tables,
    TASK: { ...SAMPLE_DB.tables.TASK, partition: { column: "archived", key: (v) => (v ? "archived" : "active") } },
    WORK_LOG: { ...SAMPLE_DB.tables.WORK_LOG, partition: { column: "excluded", key: (v) => (v ? "archived" : "active") } },
    DAY_NOTE: {
      ...SAMPLE_DB.tables.DAY_NOTE,
      columns: [...SAMPLE_DB.tables.DAY_NOTE.columns, { key: "archived", name: "archived", type: "boolean" }],
      partition: { column: "archived", key: (v) => (v ? "archived" : "active") },
    },
  },
};

/**
 * 作業記録に開始の索引を、サブタスクに親のタスクの索引を持たせた定義（test/index.test.js）。ほかの表は SAMPLE_DB と同じ
 */
const SAMPLE_INDEXED_DB = {
  ...SAMPLE_DB,
  tables: {
    ...SAMPLE_DB.tables,
    SUBTASK: { ...SAMPLE_DB.tables.SUBTASK, indexes: [{ column: "taskId" }] },
    WORK_LOG: { ...SAMPLE_DB.tables.WORK_LOG, indexes: [{ column: "start" }, { column: "recorder" }] },
  },
};

/**
 * 作業記録を開始の年ごとの区画に分け、区画ごとに索引を持たせた定義（test/shapes.test.js）。ほかの表は SAMPLE_DB と同じ
 */
const SAMPLE_PARTITIONED_INDEXED_DB = {
  ...SAMPLE_DB,
  tables: {
    ...SAMPLE_DB.tables,
    WORK_LOG: { ...SAMPLE_PARTITIONED_DB.tables.WORK_LOG, indexes: SAMPLE_INDEXED_DB.tables.WORK_LOG.indexes },
  },
};

/** シートの形の変更（テストで足す。test/upgrade.test.js） */
const SAMPLE_UPGRADES = [];

/** 新しいスプレッドシートの初期値 */
const SAMPLE_DEFAULTS = {
  TEMPLATE: [
    { template: "不具合修正", order: 1, name: "調査" },
    { template: "不具合修正", order: 2, name: "修正" },
    { template: "不具合修正", order: 3, name: "レビュー" },
  ],
};

/** @param {any} value 空でないセルの値 */
function sampleRankFromCell_(value) {
  return typeof value === "number" ? `n${String(value).padStart(6, "0")}` : String(value);
}

function tables_(spreadsheet) {
  return gssdbOpen_(SAMPLE_DB, spreadsheet);
}

function prepareDb_() {
  return gssdbPrepareDb_({ ...SAMPLE_DB, baseline: { defaults: SAMPLE_DEFAULTS } });
}

function rebuildIndexes_() {
  return gssdbRebuildIndexes_(SAMPLE_DB);
}
