# gss-db 設計

Google Apps Script（GAS）で、スプレッドシートを DB にして読み書きするフレームワーク。今の形を書く。決めた理由は [adr/](adr/README.md)。

## 1. 方針

- API はシートの性質に合わせる。1 つの処理は「読む表を決めて 1 回で読む → 変更をまとめる → 版を確かめて 1 回で書く」の形にする。SQL・結合・トランザクションのような RDB の書き方のまねはしない（[ADR 0001](adr/0001-sheet-shaped-api.md)）。
- 表の読み書きは、すべて Sheets API（高度なサービス `Sheets`）で行う。SpreadsheetApp は DB の準備（8 章）と、区画のシートを作るときだけに使う。
- GAS のライブラリにはしない。ソースを使う側の `src/gssdb/` に写して、使う側のコードと一緒に push する（[ADR 0002](adr/0002-distribute-by-npm-and-sync.md)）。
- 使う側のアプリは、業務の単位の関数（リポジトリ）からだけ、このフレームワークを使う（6 章）。

## 2. 表の形

- 1 つのシートを 1 つの表にする。1 行目が見出し、2 行目からデータ。
  - 増え続ける表は、区画のキーごとのシートに分けてもよい（区画の表。9 章）。区画のシートも、同じ形の表。
  - 大きな表は、列の値の順に並べた索引を持ち、値・範囲・ID で要る行だけを読んでもよい（索引のある表。10 章）。シートは 1 つのまま。
  - 区画と索引の両方を書けば、区画ごとのシートの中に索引を持つ（10 章の最後）。
- 列は見出しの名前で引く。見出しの空白・改行の違いは無視する。シートの列の並びは自由に変えてよい。
- 定義に無い列（人が足した列・数式）には触らない。書くのは、定義の列のいちばん右の列までで、元の値に重ねて書く。
- versioned の表:
  - 各行に ID と版を持つ。ID の付け方（UUID・連番・使う側が渡す）は表の定義で選ぶ（3 章）。
  - 更新では、読み込んだときの版と今の版を比べ、違えば書かない（楽観的な排他）。書いたら版を 1 増やす。
  - 作成日時・作成者・最終更新日時・最終更新者のような列は、フレームワークは知らない。持つかどうか・key・何を入れるかは使う側が決め、表の定義の `onInsert`・`onUpdate`・`onDelete` で入れる（3 章。[ADR 0012](adr/0012-stamps-by-table-hooks.md)）。
  - 行番号には頼らない。行番号は「場所の手がかり」として使い、合わなければ ID 列から探し直す。
- versioned でない表（マスタ）は、ID・版を持たない（`id` という列があれば、使う側の列）。人がシートを直接直す表で、既定では CacheService に置く（7 章）。
- 行は消さない（論理削除。[ADR 0005](adr/0005-logical-delete.md)）。取り除くのは、利用を止めて人が実行する表の整理（5.9）だけ。
  - どの表にも、削除の列（key が `deleted`、型が boolean）を持つ。削除は、この列を true にする。
  - 削除の行は、読み込み（`readAll`・`get`・`readRange`・`readColumns`・`gssdbLoad_`・キャッシュ）に出てこない。`update` などでは「見つかりません」になり、同じ ID で足し直すこともできない。
  - 消し方は 2 通り。`deleteById`・`gssdbDeleteRecords_` は、削除の列と版と、定義の `onDelete` が返した列を書く。`update` などの更新で削除の列を true にすると、ほかの更新と同じく `onUpdate` を呼ぶ。更新で変えさせないときは、定義の `fixedKeys` に `deleted` を書く。
  - 削除の行は探せないので、消した行を戻す API は無い（戻すときは、人がシートで直す。表の整理で取り除いた行は戻せない）。
  - 行番号がずれないので、読んだ行番号（`_row`・`rowHint`）がいつも当たる。ただし、人がシートで行を消す・並べ替えるのは止められず、表の整理でもずれる（ID で探し直す）。
  - 削除の行もシートに残るので、読む量・セルの数は減らない。減らすには、表の整理（5.9）を実行する。
  - マスタの「使用中」のような使う側の列とは別のもの。「使用中」が false の行は、読み込みには出てきて、選べないだけ。削除の行は、読み込みに出てこない。
- 空のセルは null（boolean の列は false）として読む。日付の列は Date として読み、通し番号で書く。日付の列には、DB の準備で表示形式を付ける。
- 書き込みは RAW で行い、文字を式・数値として読ませない。

## 3. 定義（使う側が渡すもの）

使う側は、定義（`GssdbDef`）を 1 つ持つ。トップレベルには値だけを書き、ほかのファイルの関数は、定義の中の関数から呼ぶ（4 章の読み込み順）。

```js
const DB_DEF = {
  tables: {                                        // キーは使う側の名前。最初の表でも「新しいスプレッドシートか」を決める（8 章）
    TASK: { sheetName: "tasks", versioned: true,
      system: { id: { generate: "sequential" } },    // gss-db が使う列（下の「システムの列」）。省けば、UUID の id・version・deleted
      columns: [                                     // 使う側の列だけを書く
        { key: "title", name: "title", type: "text" },
        { key: "sortOrder", name: "sort_order", type: "rank" },
        ...STAMP_COLUMNS,                            // created_at・created_by・updated_at・updated_by（使う側の列）
      ], ...STAMPS },                                // onInsert・onUpdate・onDelete（下の例）
    PERSON: { sheetName: "people", versioned: false, columns: [/* … */] },   // キャッシュする（cached: false で外せる）
    WORK_LOG: { sheetName: "work_logs", versioned: true,   // 区画の表（9 章）。シートは「work_logs_2026」など
      partition: { column: "start", key: (v) => String(v.getFullYear()) },
      columns: [/* …、start（日時） */] },
    DAILY_LOG: { sheetName: "daily_logs", versioned: true,   // 索引のある表（10 章）
      indexes: [{ column: "start" }, { column: "taskId" }],   // 1 つの { } が 1 つの索引（いくつでも）
      columns: [/* … */] },
    VISIT_LOG: { sheetName: "visit_logs", versioned: true,   // 区画の中の索引
      partition: { column: "start", key: (v) => String(v.getFullYear()) },
      indexes: [{ column: "start" }],
      columns: [/* … */] },
  },
  columnTypes: {                                   // 使う側の列の型
    rank: { fromCell: (value) => parseRank_(value) },      // 空でないセルの読み方
    dueDate: { like: "date" },                     // 書き方・表示形式・空のときの値は like の型と同じ
  },
  fixedKeys: ["createdAt", "createdBy", "updatedAt", "updatedBy", "importedRow"],   // changes で変えられない列（ID・版のほかに）
  baseline: DB_BASELINE,                           // 新しいスプレッドシートを作り始める形と初期値（8 章）
  upgrades: () => DB_UPGRADES,                     // シートの形とデータの変更の一覧（8 章）
  upgradeSheetName: "_gssdb_upgrades",             // 実行した変更の記録（省くとこの名前）
  catalogSheetName: "_gssdb_catalog",              // 区画の目録（省くとこの名前。区画の表があるときだけ作る）
  indexSheetName: "_gssdb_index",                  // 索引（省くとこの名前。索引のある表があるときだけ作る）
  sequenceSheetName: "_gssdb_sequences",           // 連番の記録（省くとこの名前。連番の表があるときだけ作る）
  currentUser: () => currentUser_(),               // 変更を実行した人（省くとメールアドレスの @ より前）
  adminFunctions: { prepareDb: "prepareDb", rebuildIndexes: "rebuildIndexes" },   // エラーの案内に出す、使う側の関数の名前（8 章）
  cache: { prefix: "my-app:master:v1:", enabled: () => cacheEnabled_() },
};

// 作成日時などの入れ方（どの列に何を入れるかは使う側が決める。同じものを使う表に渡す）
const STAMPS = {
  onInsert: (record, { user, now }) => ({
    createdAt: record.createdAt || now, createdBy: record.createdBy || user, updatedAt: now, updatedBy: user }),
  onUpdate: (next, current, { user, now }) => ({ updatedAt: now, updatedBy: user }),
  onDelete: (current, { user, now }) => ({ updatedAt: now, updatedBy: user }),
};
```

### システムの列

gss-db が使う列は、使う側の列（`columns`）と分けて `system` に書く（[ADR 0016](adr/0016-system-columns.md)）。`columns` に書くと、開くときに Error。

| key | どの表 | 書けるもの | 値を決めるのは |
|---|---|---|---|
| `id` | versioned の表 | `name`（見出し。既定 `id`）・`generate`・`type` | `generate` による。更新では変えられない |
| `version` | versioned の表 | `name`（既定 `version`） | gss-db。更新では変えられない |
| `deleted` | すべての表 | `name`（既定 `deleted`） | 削除の API。更新でも true にできる（2 章） |

`generate`（ID の付け方）:

| 値 | ID | 型 |
|---|---|---|
| `uuid`（既定） | 足す行に無ければ、UUID（`gssdbNewId_` と同じ UUIDv7）を付ける。渡す ID は、どの版の UUID でもよい | 文字列 |
| `sequential` | 足す行に無ければ、1 からの連番を付ける（5.4） | 数値 |
| `none` | 付けない。足す行に無ければ Error | `type` で選ぶ（`id` は文字列。既定。`number` は正の整数だけ） |

- レコードでは、使う側の列と同じく `id`・`version`・`deleted` で読む。
- ID の付け方と索引（`indexes`）は別の設定。索引のある表には ID の索引も付くので、どの付け方でも、ID で探すのが速くなる（10 章）。
- DB の準備で新しく作るシートの列は、ID・使う側の列・版・削除の列の順。

### そのほかの決まり

- `onInsert`・`onUpdate`・`onDelete`（versioned の表だけ。どれも省ける）は、書く行に重ねる値（列の key ごと）を返す。ID・版・削除の列・定義に無い列を返すと Error。`fixedKeys` の列は書ける。
  - `onInsert(record, ctx)`: `insertMany`・`replaceAll`・`gssdbWriteBatch_` の追加。ID・版を付けたレコードを受け取る。`replaceAll`（移行）で前の値を残したい列は、レコードの値を優先する（上の `createdAt` のように）。
  - `onUpdate(next, current, ctx)`: `update`・`updateMany`・`gssdbWriteBatch_` の更新（削除の列を true にする更新・区画を移る更新も）。変更を重ねて版を上げたレコードと、読み直した行を受け取る。
  - `onDelete(current, ctx)`: `deleteById`・`gssdbDeleteRecords_`。消す行を受け取る。区画を移る更新の、前の区画の行では呼ばない。
  - `ctx` は `{ user, now }`。`user` は書き込みに渡した user（無ければ ""）、`now` はその書き込みの時刻（1 回の呼び出しの中は同じ。`gssdbWriteBatch_`・`gssdbDeleteRecords_` は `now` を渡せる）。
- 組み込みの列の型: `id`・`text`・`url`（文字列）、`number`、`boolean`、`date`・`datetime`（Date）。
- 表の定義には、使う側が自由に項目を足してよい（フレームワークは見ない）。
- シート名（`sheetName`）・見出し（`name`）は、英語の snake_case にすることを勧める（見出しは列の key を snake_case にしたもの。上の例）。RDB に移すときに、表名・列名をそのまま使えるため（[ADR 0013](adr/0013-english-snake-case-names.md)）。gss-db が作る隠しシート（目録・索引・連番の記録・変更の記録）も、名前・見出し・値をこの形にしている。
- 型は JSDoc の `@typedef`（`src/gssdb/open.js`）: `GssdbDef`・`GssdbTableDef`・`GssdbSystemDef`・`GssdbColumnDef`・`GssdbColumnType`・`GssdbPartitionDef`・`GssdbIndexDef`・`GssdbHookContext`・`GssdbUpgrade`・`GssdbUpgradeContext`・`GssdbRecord`・`GssdbAnyTable`（`GssdbTable` か `GssdbPartitionedTable`）・`GssdbTables`。`preload` の要素の型（`GssdbPreload`・`GssdbPreloadRow`）は `src/gssdb/preload.js`。

## 4. 名前と、GAS の制約

GAS のスクリプトは import / export が無く、すべてのファイルが 1 つのグローバルスコープを共有する（[ADR 0003](adr/0003-names-prefixed-with-gssdb.md)）。

| 種類 | 名前 | 例 |
|---|---|---|
| 公開する関数 | `gssdb` + 名前 + `_` | `gssdbOpen_`・`gssdbLoad_` |
| 公開するクラス | `Gssdb` + 名前 | `GssdbTable`・`GssdbError` |
| 公開する定数 | `GSSDB_` + 名前 | `GSSDB_VERSION`・`GSSDB_CACHE_SECONDS` |
| フレームワークの中だけで使うもの | `gssdb_` + 名前 + `_` | `gssdb_batchGetValues_` |
| `GssdbTable` の中だけで使うメソッド | 名前 + `_` | `layout_`・`rangeName_` |

- 関数の名前の末尾を `_` にするのは、`google.script.run`（画面）から呼べないようにするため。
- ファイルの読み込み順は、パスのアルファベット順。どの順に読み込まれても動くよう、トップレベルでは、ほかのファイルのクラス・定数・関数を使わない（使う側の定義も同じ）。
- `test/open.test.js` が、名前の決まりと、読み込み順に頼っていないことを確かめる。

## 5. API

### 5.1 表を開く

| API | 内容 |
|---|---|
| `gssdbOpen_(def, spreadsheet?)` | 定義の表ごとの `GssdbTable`（区画の表は `GssdbPartitionedTable`。公開メソッドは同じ。キーは定義と同じ）。呼ぶたびに新しく作る。読んだ内容・目録は、その結果の中（= 1 回の実行の中）だけ使い回す |
| `gssdbCurrentSpreadsheet_()` | 既定のスプレッドシート（スクリプトが紐づくもの）。使う側は `SpreadsheetApp.getActiveSpreadsheet()` を直接使わず、これを使う |
| `gssdbWithSpreadsheet_(spreadsheet, fn)` | fn の間だけ、既定のスプレッドシートを差し替える（本物の GAS での検証で、一時的なスプレッドシートを使うため） |

### 5.2 読む

| API | 内容 | Sheets API の呼び出し |
|---|---|---|
| `gssdbLoad_(tables, { headersOf, noCache })` | 複数の表をまとめて読む。表の代わりに `{ table, by: { 列: 値 } }`（条件が 1 つなら `{ table, column, value }` でもよい）を渡すと、`readBy` がその条件で読むものだけを読む。行は、同じ条件の `table.readBy` で受け取る（合う行が無くても通信しない）。`headersOf` の表は見出しだけを読む（追加するだけの大きな表・あとで `readBy` する表）。キャッシュする表は、キャッシュにあればそれを使う | 1 回。要る行だけを読む条件があれば、`readBy` と同じ 2〜3 回（いくつの表でも。全部を読む表は最初の回と一緒に読む） |
| `table.readAll()` | すべての行（読んでいなければ読む） | 0〜1 回 |
| `table.get(id)` | ID の行（無ければ null）。全体を読んで探す（索引のある表は 5.8） | 0〜1 回 |
| `table.readRange(column, { from, to, preload })` | 列の値が `from` 以上・`to` 未満の行（どちらも省ける。値が空の行は入らない）。列の値の順（同じ値はシートの行の順）に返す。数値・日付・日時・文字の列ならどの列でもよい（boolean の列は Error）。1 つのシートの表は全体を読んで絞る（区画の表は 5.7、索引のある表は 5.8）。読んだ内容は使い回す | 0〜1 回（`preload` の表も同じリクエストで読む。行の指定は渡せない） |
| `table.readBy(column, value)`・`table.readBy({ 列: 値, … })` | 列の値が同じ行（条件がいくつかあれば、すべてに合う行）。値が配列なら、どれかと同じ行。どの型の列でもよい（boolean の列の空のセルは false）。順は `readAll` と同じ（シートの行の順。区画の表は、区画のキーの順）。空の値（null・undefined・""）・空の条件（`{}`）と、boolean の列に真偽値でない値は Error。値が空の配列なら、通信せずに空を返す。読む範囲は下の「列の値で探す」（[ADR 0021](adr/0021-read-matching-rows.md)） | 0〜3 回 |
| `table.readColumns(keys)` | いくつかの列だけ（大きな表の全体を読まずに、並び順を決めるなど）。削除の列も同じリクエストで読み、削除の行を飛ばす。使い回さない | 1〜2 回 |
| `table.reloadIfCached()` | キャッシュから読んでいたら、シートから読み直す（キャッシュも新しくなる）。読み直したかを返す | 0〜1 回 |
| `table.clearCache()` | この実行の中で読んだ内容を捨てる（キャッシュは消さない） | 0 回 |

列の値で探す（`readBy`・`gssdbLoad_` の `{ table, by }`）:

```js
gssdbLoad_([                                                     // いくつの表でも、それぞれの回を 1 回にまとめる
  { table: t.SUBTASK, by: { taskId: id } },
  { table: t.NOTE, by: { taskId: [id1, id2], archived: false } },
]);
const subtasks = t.SUBTASK.readBy("taskId", id);                 // 読んであるので通信しない
const notes = t.NOTE.readBy({ taskId: [id1, id2], archived: false });
```

- 条件の列のどれかに索引があれば、索引で読む（5.8）。次からは、索引が無いときの読み方。
- versioned の表は、要る行だけを読む。1 回目に見出し（読んであれば無い）、2 回目に ID・条件の列・削除の列、3 回目に合う行（無ければ読まない）。近い行は 1 つの範囲にまとめ、範囲が多すぎるときは、間の行も一緒に読んで 1 回に収める。
- 見出しは、先に別の表を読む `gssdbLoad_` があれば、その `headersOf` に渡しておくと、回数を増やさずに読める。
- 次のときは、条件の区画（無ければ表）の全部を 1 回で読む: 条件が区画の列だけ・区画の列のほかは boolean の列が false の条件だけ（空のセルの行を落とさないため）・versioned でない表。
- 表の全部（条件の区画の全部）を読んであれば、通信しない。小さいと分かっている表は、先に `gssdbLoad_([t.TASK])` で全部を読むほうが速い。
- 要る行だけを読んだ表は、全部を読んだとは扱わない。読んだ行は、同じ条件の `readBy` だけが使い回し、その表に書いたら捨てる。
- ロックを取らずに読むとき、列を読む回と行を読む回の間に、ほかの人が書くことがある。
  - 読んだ行の ID・条件の列・削除の列を確かめ、違う行は返さない。値が変わって合わなくなった行・消えた行も返さない。
  - 行が動いていたら（人が行を消した・並べ替えた、区画を移った）、列から 1 回だけ探し直す（合わなかった表だけ。通信は 2 回増える）。それでも動いていれば、条件の区画（無ければ表）の全部を読んで絞る（さらに 1 回）。区画の表は、探し直す前と全部を読む前に、目録も読み直す（1 回ずつ）。全部を読むのも失敗したら（応答が大きすぎるなど）、欠けた結果を返さずに Error にする。
  - 表示・検索のための読み込みでは、ロックは要らない。結果は、列を読んだ時点で合っていた行（そのあと合わなくなった行を除く）になる。列を読んだあとに足された・合うようになった行は、結果に入らない。
- 読んだ結果で書いてよいかを決めるとき（例: 子の行が無ければ消す）は、読み込みと書き込みを同じロックの中で行う（5.4）。直前に足された行を見落とすと、間違った書き込みになるため。
  - その表に書く処理が、すべて同じロックを使っていることが前提になる。本人のロックだけで書く処理がある表では、全員共通のロックを取っても、その書き込みは止められない。
  - 人がシートを直接直すのは、ロックでは止められない。

### 5.3 書く

書き込みはロック（5.4）の中で呼ぶ。

| API | 内容 | Sheets API の呼び出し |
|---|---|---|
| `table.insertMany(records, user)` | 末尾に追加する（versioned の表は ID・版を付け、`onInsert` の値を重ねる。削除の列は false。true の行は Error） | 見出しを読んでいなければ 1 回 ＋ append 1 回。連番の表は、番号と見出しを読む 1 回 ＋ 番号の書き込み 1 回 ＋ append 1 回 |
| `table.reserveIds(count)` | 連番を先に取る（連番の表だけ。親と子を一緒に作るなど、書く前に ID が要るとき）。取った番号を、足す行の `id` に入れる。使わなければ欠番になる | 読み込み 1 回 ＋ 書き込み 1 回 |
| `table.update(id, changes, { expectedVersion, user, rowHint, partitionHint, preload, guard })` | 1 行の一部の項目を更新する。行は必ず読み直して版を比べる。`changes` は、読み直した行を受け取る関数でもよい。版を 1 上げ、`onUpdate` の値を重ねる | 読み込み 1 回（`rowHint` が合っていれば。見出し・行・`preload` の表と行を同じリクエストで読む）＋ 書き込み 1 回 |
| `table.updateMany(updates, user, { preload, guard })` | 複数の行をまとめて更新する。結果は行ごと（版が違う・見つからない・`guard` が断った行は書かない） | 読み込み 1 回 ＋ 書き込み 1 回（`rowHint` が外れた行があれば、読み込みが 2 回増える） |
| `table.deleteById(id, { expectedVersion, user, rowHint, partitionHint, preload, guard })` | 1 行を削除する（論理削除）。`update` と同じく行を読み直して版を比べ、削除の列を true にして版を 1 上げ、`onDelete` の値を重ねる（`user` は `onDelete` に渡す）。消した行を `record` で返す | `update` と同じ（`rowHint` が合っていれば、読み込み 1 回 ＋ 書き込み 1 回） |
| `table.replaceAll(records, user)` | データの行をすべて書き換える（移行・初期値の入れ直し）。versioned の表は ID が無ければ採番し、版を 1 にし、`onInsert` の値を重ねる。削除の列はレコードの値のまま書く | clear 1 回 ＋ append 1 回 |
| `table.updateMasterRows([{ row, changes }])` | versioned でない表の行の一部の列を、読んだレコードの `_row` で更新する（削除の列を true にすれば消える） | 1 回 |
| `gssdbWriteBatch_(parts, user, { now })` | 複数の表（versioned）への追加と更新を、全部書くか何も書かないかで書く。`user`・`now` は `onInsert`・`onUpdate` に渡す。版は、この実行の中で読んだ内容（`readAll`・`readRange`。何も読んでいない・`readBy` で要る行だけを読んだときは、全部を読む）と比べ、1 行でも違えば何も書かない。読んだ行番号に書く。追加に ID が無ければ、定義の `generate` に従って付ける。消した行の ID では足せない。違うスプレッドシートの表にまたがっては書けない（Error） | 1 回（spreadsheets.batchUpdate）。連番の行を足すときは、番号を読む 1 回が増える（番号も行と同じ 1 回で書く） |
| `gssdbDeleteRecords_([{ table, records }], user, { now })` | 読んだレコードの行を、いくつかの表からまとめて削除する（論理削除）。読んだ `_row` の行の削除の列を true にする。versioned の表は版も 1 上げ、`onDelete` が返した列も書く（`user`・`now` は `onDelete` に渡す。どちらも省ける）。版は比べない | 1 回（spreadsheets.batchUpdate） |

- `preload`: 書いてよいかを確かめるのに要る表・行。書く行と同じリクエストで読む。表と行の指定は混ぜてよい。
  - 表（`t.TASK`）: 全体を読む。
  - 行の指定（`{ table: t.TASK, id, rowHint, partitionHint }`。versioned の表だけ。[ADR 0019](adr/0019-preload-rows.md)）: その行だけを読む。`guard` の中の `t.TASK.get(id)` は、通信せずにその行を返す（無い行・削除の行・ID が空なら null）。同じ表の行をいくつ指定してもよい。
    - `rowHint` が無い・外れたときは、`guard` を呼ぶ前に、ID で探す（外れた行はまとめて。読み込みが 2〜3 回増える）。
    - 指定していない ID の `get` は、ふだんの `get` と同じ（5.2）。`readAll`・`readRange`・`readColumns`・`gssdbWriteBatch_` は、行の指定で読んだ行を使わない（全部を読んだとは扱わない）。
    - その表をもう全部読んでいれば読まない。もう指定で読んだ行も、その表に書くまで読み直さない。その表に書くと、指定で読んだ行は捨てる。
- `guard`: 読み直した行（と `preload` の表・行）で、書いてよいかを確かめる。`update`・`deleteById` では書けなければ投げ、`updateMany` では理由の文字列を返す。
- `update`・`updateMany`・`gssdbWriteBatch_` の更新で削除の列を true にすると、その行は消える（`onUpdate` も呼ぶ）。定義の `fixedKeys` に `deleted` を書けば、これらでは変えられなくなる（`updateMasterRows` は `fixedKeys` を見ない）。
- レコードの `_row` はシートの行番号、`_partition` は区画の表の区画のキー（どちらも場所の手がかり。区画の無い表には `_partition` は無い）。画面に渡して、次の保存の `rowHint`・`partitionHint` に使ってよい（`updateMany` は行ごとに渡す）。計算には使わない（9 章）。
- `rowHint` の行が外れたとき（ID が違う・削除の行・シートの行数より下）は、ID 列から探す（読み込みが 2〜3 回増える）。

### 5.4 排他・ID・エラー

| API | 内容 |
|---|---|
| `gssdbWithScriptLock_(fn, timeoutMs?)` | 全員共通のロック（Web アプリからの書き込みがすべて順番になる。シートを直接編集したものには効かない）。同じ実行の中で入れ子に呼んだら、取り直さずにそのまま fn を呼ぶ（本人のロックの中から呼んだときは取る） |
| `gssdbWithUserLock_(fn, timeoutMs?)` | 本人のロック（同じ人の 2 つのタブを順番にする）。本人の行だけを書く表に使う |
| `gssdbNewId_()` | 行の ID（UUIDv7。作った時刻の順に並ぶ。同じミリ秒の中の順は決まらない）。ID から作った時刻が分かる（[ADR 0023](adr/0023-uuid-v7.md)） |
| `gssdbNumberKey_(value, size?)` | 数値を、並びを保つ区画のキーにする（0 以上の数値を size ごとにまとめ、桁をそろえた文字列）。例: `partition: { column: "id", key: (v) => gssdbNumberKey_(v, 1000) }` |
| `GssdbError` | 利用者に見せてよいエラー（DB の準備をしていない・ほかの人の保存が続いているなど）。使う側は、画面から呼ぶ関数で利用者へのメッセージにする |

連番の ID（`generate: "sequential"`。[ADR 0017](adr/0017-sequential-id.md)）:

- 最後に発行した番号を、本体のスプレッドシートの隠しシート（`sequenceSheetName`。既定「_gssdb_sequences」。列は `table`・`last_id`）に、表ごとに 1 行で持つ。区画の表も、全部の区画で 1 つの番号を使う。
- 番号を読んでから行を書き終えるまで、gss-db がスクリプトのロックを取る（使う側がロックを取っていなくても、本人のロックだけでも重複しない）。ロックは、シートへの直接の入力と、別のスクリプトからの書き込みには効かない。
- 番号は使い回さず、行より先か、行と同じ 1 回で進める。途中で失敗すると欠番になる（重複はしない）。
- 足す行に渡せる ID は、発行した番号だけ（`reserveIds` で取ったもの）。まだ発行していない番号・正の整数でない値は Error。`replaceAll` はどの正の整数も受け入れ、記録をいちばん大きい ID まで進める。
- 記録のシート・行が無い、値が壊れているときは GssdbError（1 から始めない）。DB の準備と索引の作り直しが、今ある行（削除の行も）のいちばん大きい ID に合わせて直す（シートを作るのは DB の準備だけ）。小さくはしない。

### 5.5 表でないシート

ほかのスプレッドシートの決まった形のシート（人が使う帳票・ほかのアプリが作るシートなど）を読み書きする部品。表としては扱わない。

| API | 内容 |
|---|---|
| `gssdbSheetsGet_(spreadsheetId, ranges)` | A1 表記の範囲を 1 回で読む（日付は通し番号） |
| `gssdbSheetsUpdate_(spreadsheetId, data)` | 複数の範囲に 1 回で書く（RAW） |
| `gssdbQuoteSheetName_(name)`・`gssdbColumnLetter_(no)` | A1 表記の部品 |
| `gssdbSerialToDate_(serial)`・`gssdbDateToSerial_(date)` | 通し番号と Date の変換（スプレッドシートとスクリプトのタイムゾーンを同じにしておく） |

### 5.6 回数の待ち・計測

| API | 内容 |
|---|---|
| `gssdbWithQuotaWait_(limit, fn)` | fn の間だけ、Sheets API の呼び出しを 1 分あたり limit 回までにする（11 章） |
| `gssdbWithStats_(fn)` | fn を実行し、`{ result, stats }` を返す。`stats`: `ms`（全体）・`waitMs`（そのうち、回数の上限で待った時間）・`readMs`・`writeMs`（Sheets API の時間。回数の待ちは入れない）・`convertMs`（読んだ値をレコードに変える時間）・`rowsRead`（Sheets API が返した行の数。見出しの行・列だけの範囲の行も数える）・`reads`・`writes`（回数）。時間はミリ秒。入れ子に呼んでもよい（内側の値は外側にも足す） |

### 5.7 区画の表（`GssdbPartitionedTable`）

公開メソッドは `GssdbTable` と同じ（引数・結果も同じ）。違うのは、読む区画・書き方・回数。回数は、目録をキャッシュから読めたとき（無ければ、最初に目録を読む 1 回が増える）。同じスプレッドシートの区画は 1 回で読む（違うスプレッドシートの区画があれば、スプレッドシートごとに 1 回）。

| API | 読む区画・書き方 | Sheets API の呼び出し |
|---|---|---|
| `readRange(区画の列, { from, to, preload })` | キーが key(from)〜key(to) の区画（to と同じ値は範囲に入らないが、key(to) の区画は読む）。from・to を省けば、その側は絞らない | 0〜1 回 |
| `readBy(区画の列, value)`・`gssdbLoad_([{ table, column: 区画の列, value }])` | キーが key(value) の区画だけ（無ければ空。作らない。値が配列なら、それぞれの区画）。`gssdbLoad_` には、いくつかの表のそれぞれの値と、全部を読む表を一緒に渡せる | 0〜1 回 |
| `readBy({ 区画の列: 値, ほかの列: 値 })` | キーが key(値) の区画の中の、合う行だけ（5.2） | 0〜3 回 |
| `readBy(ほかの列, value)` | 全部の区画の中の、合う行だけ（5.2。もう全部を読んだ区画は読まない） | 0〜3 回 |
| `readRange(ほかの列)`・`readAll`・`get`・`gssdbLoad_([表])` | 全部の区画（一部の区画を読んであれば、残りの区画だけを読む） | 0〜1 回 |
| `readColumns(keys)` | 全部の区画 | 2 回（見出しを読んでいれば 1 回） |
| `insertMany(records, user)` | 区画ごとに末尾に追加する（区画が無ければ作る）。区画が複数なら、途中で失敗すると一部の区画だけ書かれる。`_row` は区画の行番号 | 見出し 1 回 ＋ 区画ごとに append 1 回 |
| `update`・`updateMany`・`deleteById` | `rowHint` の行を、`partitionHint` があればその区画だけで、無ければ全部の区画で読み、ID が合う区画を使う（外れたら、全部の区画の ID 列から探す）。`partitionHint` が無いと、ほかの区画のシートの行数より大きい `rowHint` は読めず、ID 列から探す（[ADR 0009](adr/0009-partition-hint.md)）。spreadsheets.batchUpdate の updateCells で、定義の列だけを書く | `GssdbTable` と同じ回数（書き込みは spreadsheets.batchUpdate 1 回） |
| `replaceAll(records, user)` | 行を区画に分けて書く（区画が無ければ作る。行が入らない区画は空にする）。`read_only` の区画があれば GssdbError | 見出し 1 回 ＋ 区画ごとに clear・append |
| `updateMasterRows` | 使えない（Error） | — |

- 区画の列が空の行は書けない（Error）。boolean の列は、空を false とする（false の区画に書く）。
- 読んでいない区画へ移る更新を `gssdbWriteBatch_` で書くと、行き先の区画の見出しを読む 1 回が、表ごとに増える。先に `gssdbLoad_` で読むときに、同じ表を `headersOf` にも渡せば、見出しも同じ 1 回で読める。
  ```js
  gssdbLoad_([{ table: t.TASK, column: "archived", value: false }, { table: t.NOTE, column: "archived", value: false }],
    { headersOf: [t.TASK, t.NOTE] });
  ```
- 区画の列を別のキーの値にする更新（区画を移る更新）: 1 回の spreadsheets.batchUpdate で、前の区画の行を論理削除（削除の列と版 +1 だけ。`onDelete` は呼ばない）にし、新しい区画に同じ ID の行を足す（ほかの更新と同じく、変更を重ね、版 +1、`onUpdate` の値を重ねたもの）。新しい区画が無ければ先に作る（書き込みが失敗したら、空の区画が残るだけ）。返すレコードに `_row` は入らない（`_partition` は新しい区画）。削除の列を true にする更新は、区画を移らない。
- `gssdbWriteBatch_`: 区画の表と 1 つのシートの表が混ざってもよい（1 回）。版は、読んだ区画の内容と比べる（何も読んでいなければ全部の区画を読む）。読んだ区画に無い行の更新は GssdbError（「その行を含む範囲を `readRange` で読んでください」。`readBy` で読んでもよい）。ただし、`readBy` で要る行だけを読んだことがあれば、全部の区画を読んで比べる。追加の ID がすでにあるかは、読んだ区画の中で確かめる。
- `gssdbDeleteRecords_`: レコードの区画の列の値で、区画を決める。
- `read_only` の区画への書き込み（区画を移る更新の前・後を含む）は GssdbError。違うスプレッドシートにまたがる書き込みは Error。
- 定義に `indexes` もある表（区画の中の索引）は、区画ごとに 5.8 の索引のある表と同じ読み方・書き方をする。違うところは 10 章の最後。

### 5.8 索引のある表

`GssdbTable` のまま（公開メソッド・引数・結果は同じ）。違うのは、読む範囲・書き方・回数。回数は、索引の案内がキャッシュにあるとき（無ければ 1 回増える。10 章）。見出しは、読んでいなければ最初の回で一緒に読む。

| API | 読む範囲・書き方 | Sheets API の呼び出し |
|---|---|---|
| `readRange(索引の列, { from, to, preload })` | 範囲の行と、まだ索引に無い行（10 章）。`from`・`to` のどちらかだけでもよい。読んだ範囲に入る `readRange` は読み直さない。表の多くに当たる範囲（索引のページの半分より多く）なら、全部を読む | 0〜2 回（1 回目に索引と `preload` の表。索引が合わなければ、全部を読む 3 回目） |
| `readBy`・`gssdbLoad_([{ table, by }])` で、条件の列のどれかに索引がある | 索引で当たる行と、まだ索引に無い行。ほかの条件は、読んだ行を絞る。索引のある列がいくつかあれば、値の数がいちばん少ない条件の索引を使う | 0〜2 回（いくつの表でも） |
| `get(id)` | 読んだ行にあればそれを返す。無ければ、ID の索引で、その行だけ | 0〜2 回（見つからなければ、ID 列から探す 1〜2 回が増える） |
| `update`・`updateMany`・`deleteById` で、`rowHint` が無い・外れたとき | `get` と同じく索引で探す | 読み込み 2 回（外れた `rowHint` を読んでいれば 3 回） |
| `readRange(ほかの列)`・範囲を省いた `readRange`・`readAll`・`gssdbLoad_([表])` | 全部。一部だけを読んでいても、全部を読み直す | 0〜1 回 |
| `insertMany(records, user)` | 索引を書かずに、末尾に追加する。まだ索引に無い行が 100 行たまったら、足したあとに、まとめて索引に入れる | 索引の無い表と同じ（例外は下の「`insertMany` の読み込み」）。索引に入れる回は、読み込み 2〜3 回・書き込み 1 回が増える |
| 索引の列の値を変える `update`・`updateMany`・`gssdbWriteBatch_` | 中で全員共通のロックを取り、行を読み直してから、行と索引を 1 回で書く | 索引のページを読む 1 回が増える（書き込みは spreadsheets.batchUpdate 1 回） |
| 索引の列の値を変えない更新・`deleteById`・`gssdbDeleteRecords_` | 索引の無い表と同じ（索引を書かず、ロックも取らない） | 索引の無い表と同じ |
| `replaceAll(records, user)` | 全員共通のロックの中で書き、書いた行から、この表の索引を作り直す | clear・append のほかに、読み込み 2 回・書き込み 2 回 |

- `insertMany` の読み込み: 途中の空の行に書かれたことに気づくため、索引に載せた最後の行の記録も使う。
  - 見出しを読んでいなければ、見出しと同じ 1 回で読む。
  - `gssdbLoad_`（`headersOf`・表の全部）・`readAll`・`preload` の表で先に読むときは、その回と同じリクエストで記録も読んでおき、`insertMany` では読まない。
  - 次のときは、`insertMany` で記録を読む 1 回が増える: 先に読んだ回で、案内がキャッシュに無かった（その回では案内だけを読む）。見出しを、上のほかの処理（`rowHint` の `update` など）で読んだ。区画が多く、記録の範囲を 1 回のリクエストに並べきれない（後ろのキーの区画から、入る分だけを読む）。
- 関数の `changes`・定義の `onUpdate` が索引の列を変えるときは、書く前に分かったところでロックを取り、始めからやり直す。`changes` の関数・`guard` が 2 回呼ばれることがあるので、中で書き込みをしない。
- `gssdbWriteBatch_`: 版は、この実行の中で読んだ行と比べる。読んでいない行の更新と、追加の ID がすでにあるかの確かめは、全部を読まずに、索引でその行だけを読む。

### 5.9 表の整理（VACUUM）

削除の列が true の行をシートから取り除いて行を詰め、索引のある表は索引を作り直す（[ADR 0024](adr/0024-vacuum-table.md)）。**取り除いた行は戻せない。** アプリの利用を止めたメンテナンスの時間に、人が実行する（手順は [adoption.md](adoption.md) の 10 章）。

| API | 内容 |
|---|---|
| `gssdbVacuumTable_(def, tableKey, { dryRun, spreadsheet, budgetMs })` | `tableKey` は定義の `tables` のキー（versioned の表。区画・索引は、あってもなくてもよい）。`dryRun: true` なら、書かずに数だけを返す。`budgetMs`（既定 4 分 30 秒）を過ぎたら、次の書き込みに進まない |

```js
gssdbVacuumTable_(DB_DEF, "TASK", { dryRun: true });
// → { done: true, partitions: [{ partition: "active", sheetName: "tasks_active", removed: 310, remaining: 120, readOnly: false }, …] }
```

- 結果は区画ごと（区画の無い表は、`partition` が null のものが 1 つ）。実行ログにも出す。
  - `removed`: この実行で取り除いた行の数（`dryRun` なら、取り除く行の数）。`remaining`: シートに残った、ID のある行の数。
  - `done`: false なら時間切れ。true になるまで繰り返し実行する。
- 取り除くのは、消した行と、区画を移って前の区画に残った行（9 章）の両方。人が足した列の値も、行と一緒に無くなる。
- 残る行の値・ID・版・順は変わらない。`_row` は変わる。
- 全員共通のロックの中で動き、書く直前に ID・版・削除の列を読み直して、読んだときと違えば GssdbError で止まる。それでも、利用を止めずに実行してはいけない（本人のロックだけの更新と重なると、違う行に書くことがある）。
- 途中で失敗しても、残る行は失わない。もう一度実行すると続きから進む。索引を作り直す前に止まったときは、作り直すまで全部を読む（結果は正しい。実行ログに警告が出る）。
- 取り除く行が無いシートは、何も書かない（途中で止まった索引の作り直しを除く）。索引だけを作り直すには、`gssdbRebuildIndexes_` を使う。
- `read_only` の区画は整理しない（`readOnly: true` で返す）。

## 6. 使う側の書き方（リポジトリ）

使う側のアプリの画面・業務のコードは、業務の単位の読み書きの関数（リポジトリ。例: 対応中のタスクを読む・タスクを版つきで保存する）だけを使う。フレームワーク・行番号・シート名を直接扱わない。

```js
// 使う側の src/repo/subtaskRepo.js
function saveSubtaskField_({ id, key, value, version, row, partition, task }, user) {
  return gssdbWithScriptLock_(() => {
    const t = gssdbOpen_(DB_DEF);
    gssdbLoad_([t.PERSON, t.STATUS]);                   // ① 読む表を決めて 1 回で読む（マスタはキャッシュから）
    assertMasterValue_(t, key, value);                  // ② 変更を確かめる
    return t.SUBTASK.update(id, { [key]: value }, {     // ③ その行を読み直して版を比べ、1 回で書く
      expectedVersion: version, user, rowHint: row, partitionHint: partition,
      preload: [{ table: t.TASK, id: task.id, rowHint: task.row, partitionHint: task.partition }],   // 親の行だけを一緒に読む
      guard: (current) => assertTaskNotArchived_(t, current.taskId),
    });
  });
}
```

- 1 行ずつ読む・ループの中で書くと、シートでは極端に遅くなる。読む表を先に決めて `gssdbLoad_` で読み、書き込みは `updateMany`・`gssdbWriteBatch_` にまとめる。
- RDB に載せ替えるときは、リポジトリの中身だけを替える。フレームワークは関わらない。
- エンティティは、レコードに JSDoc で型を付けたもの（クラスにしない。レコードはコピーして返すので、メソッドは残らない）。画面とは、リポジトリで DTO（Date は文字列。次の保存に使う版と `_row`・`_partition` を持つ）に変えて受け渡す。
- 一通りの見本: [examples/equipment-loan/](../examples/equipment-loan/README.md)（定義・エンティティ・DTO・リポジトリ・画面から呼ぶ関数・テスト）。

## 7. マスタのキャッシュ

- versioned でない表を CacheService（スクリプトのキャッシュ。利用者全員で共有）に置く。表ごとに `cached: false` で外せる。定義の `cache.enabled` が false を返すと、どの表もキャッシュを使わない。
- versioned の表は置かない（`cached: true` は `gssdbOpen_` で Error。[ADR 0010](adr/0010-no-cache-for-versioned-tables.md)）。共有したい一覧は、使う側のリポジトリで、画面に返す DTO を短い期限で置く（書き込みの確かめには使わない）。
- 置くのは、Sheets API で読んだ値（見出しの行を含む 2 次元配列。削除の行も含む。レコードにするときに飛ばす）。キーは「`cache.prefix`（既定 `gssdb:v1:`）＋スプレッドシートの ID＋シート名」。有効期限は 6 時間（CacheService の上限）。
- キャッシュが消えるとき:
  1. 使う側が `gssdbClearCache_(tables)` を呼んだとき。人がシートを直接直しても、キャッシュは自動では消えない。使う側は、管理者が呼べる入口（メニューなど）を用意する。
  2. フレームワークがその表に書いたとき（`insertMany`・`replaceAll`・`updateMasterRows`・`gssdbDeleteRecords_`）と、DB の準備のあと
  3. 有効期限
- キャッシュが古いかもしれないとき（保存の確認で、マスタに値が見つからないなど）は、`reloadIfCached()` でシートから読み直して確かめ直す。
- CacheService の失敗・値が大きすぎる・キャッシュの見出しが今の定義と合わないときは、シートから読む（動きは変わらず、遅くなるだけ）。
- 区画の目録（9 章）も、同じ CacheService に置く（キーは「`cache.prefix`＋本体のスプレッドシートの ID＋`:`＋目録のシート名」）。`cache.enabled` が false なら置かない。区画を作ったとき・`gssdbClearCache_`（区画の表を含めて渡したとき）・DB の準備のあとに消す。区画の表のデータはキャッシュしない（`cached: true` は Error）。

## 8. DB の準備とシートの形の変更

管理者が実行する関数は 2 つ（[ADR 0025](adr/0025-prepare-db.md)）。

| API | いつ | 内容 |
|---|---|---|
| `gssdbPrepareDb_(def, { spreadsheet })` | 新しいスプレッドシートを使い始めるとき・push のあと | スプレッドシートを、定義の今の形にする。何度実行してもよい |
| `gssdbRebuildIndexes_(def, { spreadsheet })` | 人がシートの行を直接直したあと（10 章） | 採番の記録を今ある行に合わせ、索引を作り直す。ほかは変えない |

どちらも、全部をスクリプトのロックの中で行い、結果の行を返す（実行ログにも出す）。使う側は、自分の準備を `gssdbPrepareDb_` の結果に続けてよい。

### DB の準備がすること

1. 0.3.x の gss-db が作った隠しシートを、今の形に直す（この章の最後）。
2. 新しいスプレッドシートなら、基準（`baseline`）の形のシートを作り、基準の初期値を書く。
3. 実行していない変更処理（`upgrades`）を順に実行し、1 件ずつ記録する。失敗したら、そこで止まる（4 以降は行わない）。
4. 目録・連番の記録・表のシートを作り、見出しの無い列を右端に足し、日付の列に表示形式を付ける。区画は書くときに作るので、ここでは作らない（目録にある区画には、列を足す）。
5. 連番の記録を、今ある行のいちばん大きい ID に合わせる（5.4。正の整数でない ID があれば GssdbError）。索引のシートを作り、索引のある表ごとに、全部の行から索引を作り直す（10 章）。
6. キャッシュを消す（途中で失敗したときも）。

- 新しいスプレッドシートも、今あるスプレッドシートも、同じ変更処理を通る。初期値の追加・変更・削除も、変更処理に 1 回書けば、どちらにも入る。
- 途中で止まっても、もう一度実行すれば最後まで終わる。基準を作っている間は、変更の記録のシートを別の名前（`_gssdb_upgrades_draft`）にしておき、作り終えてから今の名前にする。基準の途中で止まったら、`baseline` を変える前にもう一度実行する。
- 続けてもう一度実行しても、データと列は変わらない。
- 作り直す間に書いた行を取りこぼさないよう、だれも書いていないときに実行する（全員共通のロックは、本人のロックだけの書き込みと、人のシートへの入力を止められない）。
- 新しいスプレッドシートとするのは、変更の記録のシートも、定義の最初の表のシートも無いもの（最初の表が区画の表なら、目録のシートも sheetName のシートも無いもの）。記録のシートも見るのは、最初の表のシート名を変える処理の前に、新しいものと取り違えないため。

### 索引の作り直し

- 上の 5 だけを行う。シート・列は足さず、変更処理も実行しない。
- 実行していない変更処理がある・要るシートや列が無いときは、何もせずに GssdbError（DB の準備を案内する）。

### エラーの案内

- シートや列が無いときは DB の準備を、索引や番号が合わないときは索引の作り直しを、エラー・警告の文で案内する。
- 定義の `adminFunctions: { prepareDb, rebuildIndexes }` に、使う側の関数（やメニュー）の名前を書くと、案内にその名前を出す。省くと gss-db の関数の名前を出す。

### 基準

```js
const DB_BASELINE = {
  upgradeId: "20261210-1000-rename-xxx",        // この形に含む、最後の変更処理の id（まだ無ければ省く）
  tables: { TASK: { sheetName: "tasks", /* … */ } },   // その時点の、定義の tables の写し
  defaults: { CATEGORY: [{ name: "PC" }] },     // 新しいスプレッドシートの初期値（キーは基準の tables と同じ）
};
```

- 基準より後の変更処理が無い間は、`tables` を省いてよい（今の定義の `tables` を使う）。初めて変更処理を足すときに、その変更の前の形を写す。無いまま新しいスプレッドシートを作ると Error。
- `tables` は写しにする（今の定義の表を参照しない。あとで定義を変えると、基準も変わってしまうため）。
- 今あるスプレッドシートには、`tables`・`defaults` を使わない。初期値を直すときは、基準ではなく変更処理に書く。
- 変更処理の無い、列・空の表の追加は、定義と基準の `tables` の両方に書く。基準に無くても最後に足されるが、あとの変更処理がその列・表を書き換えるなら、新しいスプレッドシートではその時にまだ無い。

`upgrades` が増えたら、基準にまとめる。

1. 今の `tables` を `baseline.tables` に写し、変更処理で足した・変えた・消した初期値を `baseline.defaults` に反映する。
2. `baseline.upgradeId` を、`upgrades` の最後の id にする。まとめた処理は `upgrades` に残しておいてよい（新しいスプレッドシートでは実行しない）。
3. すべての環境で実行し終えたら、まとめた処理を `upgrades` から消す。
- 消したあとの版を、まとめた処理をまだ実行していないスプレッドシートで使うと、DB の準備も索引の作り直しも、何もせずに GssdbError になる（変更が抜けたままにならないように）。

### シートの形とデータの変更

一般的な Web アプリの migration（Django・Flyway など）と同じしくみ。

- 定義の `tables` は今の形だけを表す。
- 今あるシートを書き換える変更（シート名・見出しの名前の変更、列を移す・消す、初期値の追加・変更・削除など）は、定義を変えたうえで、`upgrades` の最後に変更処理（`{ id, description, run(spreadsheet, ctx) }`）を足す。
  - id は「作った日時＋内容」（例: `20261210-1000-rename-xxx`）。
  - 前と後の名前は、処理の中に書く。
  - 一度足した処理は変えない。
  - 途中で止まると、その処理は始めからやり直す。もう一度実行しても同じ結果になるように書く。
  - 新しい列に値を入れる処理は、見出しも処理の中で足す（列が足されるのは、すべての変更処理のあと）。
  - 初期値の行は、ID ではなく中身（名前など）で探す（gss-db が付ける UUID は、スプレッドシートごとに違う）。
  - `ctx.sheetsOf(シート名)` は、その表のシートの一覧（区画の表は、目録にある全部の区画のシート。それ以外は 1 つ）。区画の表の変更は、全部の区画に同じ変更をする。その変更の時点のシート名を渡す（今の定義の `tables` のキーも渡せるが、あとでシート名を変えると、新しいスプレッドシートで引けなくなる）。
  - `ctx.createTable(表の定義, 初期値)` は、初期値のある表を足す（結果に出す行を返す）。表の定義は、その時点の形を処理の中に書く。シートがあって空なら初期値だけを書き、行があれば何も書かない。
  - 表のシート名（定義の sheetName）を変えるときは、`ctx.renameTable(前の名前, 後の名前)` を使う（結果に出す行を返す）。
    - 区画の無い表は、シート名を変える。
    - 区画の表（目録に前の名前の行がある表）は、目録の `table`・`sheet_name` と、全部の区画のシート（別のスプレッドシートのものも）の名前を変える。区画のシートは「前の名前_キー」を「後の名前_キー」にする（人が付けた別の名前のシートは、そのまま）。
    - シートのあるスプレッドシートの索引の行の `sheet_name` と、連番の記録の `table` も直す。
    - 前の名前のシートが無く、後の名前のシートがあれば、変え終えたものとする（途中で失敗してやり直したとき）。どちらも無い・両方あるときは GssdbError。
    - 前か後の名前が、定義か基準の区画の表で、目録に前の名前の行が無く、どちらの名前のシートも無ければ（区画がまだ 1 つも無い）、止まらずに、変えるシートが無いことを返す（連番の記録の `table` は直す）。
    - 変えた内容は、返す前に反映する（`SpreadsheetApp.flush`）。すぐあとに `ctx.sheetsOf` を呼んでよい。
- 実行した処理は、隠しシート（`upgradeSheetName`）に `id`・`description`・`applied_at`・`applied_by` を記録する。失敗したら、それより前の処理だけが記録に残る。直してからやり直すと、失敗した処理から実行する。
- 使う側は、push のあとすぐに管理者が DB の準備を実行する手順にする。処理が増えたら、基準にまとめる。

### 0.3.x の隠しシート

- 0.3.x の gss-db が作った隠しシート（「_目録」「_索引」「_DBの更新」と、その日本語の見出し・目録の状態の値）は、DB の準備が、ほかの何よりも先に今の名前・見出し・値に直す（索引は名前だけ直し、中身は作り直す。変更の記録を見失って、実行した処理をもう一度実行しないように）。
  - 定義でシート名を決めていない隠しシートは名前を変える。見出し・値は、定義で決めた名前のシートも直す。区画のスプレッドシートの索引のシートも直す。
  - 0.3.x の名前と今の名前のシートが両方あれば、何も変えずに GssdbError。

## 9. 区画と目録

増え続ける表（記録など）は、区画のキーごとのシートに分け、目録で場所を引く（[ADR 0006](adr/0006-partition-and-catalog.md)）。使う側のコードは、表の形によらず同じ（API は 5.7）。

- 定義: 表に `partition: { column, key }` を書く。`key` は列の値（空でない）→ 区画のキー（空でない文字列）。区画のシート名は「sheetName_キー」（例: work_logs_2026）。versioned の表だけに使える。区画の列は、削除の列のほかなら、どの型でもよい。
- `readRange` で区画の列の範囲を読むなら、`key` は、値の並びを保つようにする（値が大きいほど、キーも文字の順で後ろ。例: 4 桁の年、`yyyy-MM`）。`readRange` は、これを前提に読む区画を絞る。守るのは使う側。
- 値を 1 つ指定する `readBy` は、値の並びに頼らない。真偽値の列で「ふだん読む行」と「しまった行」に分ける形は、`readBy` で読む（boolean の列は `readRange` できない）。
  ```js
  partition: { column: "archived", key: (v) => (v ? "archived" : "active") }
  ```
- 目録: 本体のスプレッドシートの隠しシート（`catalogSheetName`。既定「_gssdb_catalog」）。区画ごとに 1 行。
  | 列 | 内容 |
  |---|---|
  | `table` | 定義の sheetName |
  | `partition` | 区画のキー |
  | `spreadsheet_id` | 区画のあるスプレッドシートの ID |
  | `sheet_name` | 区画のシート名 |
  | `state` | `writable`（書ける）か `read_only`（読むだけ）。ほかの値は GssdbError。人が書き換えてよい（書き換えたら `gssdbClearCache_`） |
  | `created_at` | 区画を作った日時 |
- 目録は CacheService にも置く（7 章）。1 回の実行の中では、`gssdbOpen_` の結果の中で 1 つの目録を共有する。
- 区画は、書くときに作る（読むときは作らない。無ければ空）。全員共通のスクリプトのロックの中で（使う側のロックの中から呼んでよい）、目録をシートから読み直す → 本体のスプレッドシートにシートを作る（見出し・日付の表示形式・固定行）→ 索引もある表なら、空の索引を作る → 目録の行を足す → 目録のキャッシュを消す。シートを作ったあとに失敗しても、やり直すとそのシートを使う。
- 区画は本体のスプレッドシートに作る。人が区画のシートを別のスプレッドシートに移し、目録のスプレッドシートを書き換えれば、そのまま読める（スプレッドシートごとに 1 回）。その区画の中だけの書き込みもできるが、違うスプレッドシートにまたがる書き込み（区画を移る更新・`gssdbWriteBatch_`）は Error。
- 区画を移った行は、前の区画に削除の行として残る（同じ ID が 2 行）。ID で探す処理は、削除でない行を選ぶ。
  - 残った行も Sheets API は返すので、移しても、前の区画を読む量は減らない。どの行もいつか移る表（しまう行を分ける形）では、ふだん読む区画も、足した行の数だけ増え続ける。ときどき表の整理（5.9）を実行して取り除く。
  - `readBy` にほかの列の条件も付ければ、残った行は、ID・条件の列・削除の列だけを読む（5.2）。
- 人がシートで区画の列の値を直しても、行は移らない（`readBy`・`readRange` で見つからなくなる。次に gss-db でその行を更新すると、値の区画へ移る）。
- ロックを取らずに読むとき: `gssdbLoad_` の 1 回にまとめれば、表ごとに別々に読むより、間にほかの人の書き込みが入りにくい。ただし、1 回の読み込みのすべての範囲が同じ時点の内容であることは、gss-db では保証しない。目録は別の 1 回（かキャッシュ）で読み、違うスプレッドシートは別の 1 回になる。使う側は、親の行が見つからない子の行があっても止まらないようにし、書くときはロックの中で読み直す。
- 区画の表を数式で集めるとき（view）は、目録にある全部の区画を集め、削除の列が false の条件を付ける。

使う側が守ること（区画・索引を、使う側のコードを変えずに入れられるように）:

- シート名・スプレッドシート・行番号を計算に使わない。表は `gssdbOpen_` から受け取り、スプレッドシートは表の中に閉じる（`spreadsheet_` は外から使わない）。
- `_row`・`_partition` は場所の手がかりとしてだけ受け渡す（画面との受け渡しと `rowHint`・`partitionHint`・`updateMasterRows`・`gssdbDeleteRecords_`）。区画の表の `_row` は、その区画のシートの行番号。
- `rowHint` を渡すところでは、区画の無い表でも `partitionHint` に `_partition` を渡しておく（区画の無い表では `_partition` が無く、渡しても使わない）。区画を入れたあと、渡していないと、`rowHint` の更新が遅くなることがある（5.7）。
- 大きな表の一部の行（例: 最近 1 か月）だけが要るときは、`readRange` で読む。区画の表なら範囲の区画だけを、索引のある表なら範囲の行だけを読む（10 章）。親の行から子の行を引くような、値で探す処理は `readBy` で書いておく。返す順は列の値の順で、表の形によらない。

## 10. 索引

大きな表で、列の値の順に並べた「値 → 行番号と ID」を索引に持ち、`readRange`・`readBy`・ID で探す処理で、要る行だけを読む（[ADR 0022](adr/0022-sorted-index.md)）。データの行は動かさない・並べ替えない。行番号はフレームワークの中だけで使い、使う側には出さない。使う側のコードは、索引の有無によらず同じ（API は 5.8）。

- 定義: 表に `indexes: [{ column: 列の key }, …]` を書く。1 つの `{ }` が 1 つの索引（いくつかの列を組み合わせた索引ではない）。数値・日付・日時・文字の列に使える。versioned の表だけに使える。キャッシュする表（`cached: true`）には使えない（Error）。変えたら DB の準備を実行する。
- 索引のある表には、ID の索引も自動で付く（書かなくてよい）。

### 索引のシート

データのシートと同じスプレッドシートの隠しシート（`indexSheetName`。既定「_gssdb_index」）1 枚に、そのスプレッドシートの全部の表・列の索引を持つ。1 行が 1 ページ。

| sheet_name | column | from | to | entries |
|---|---|---|---|---|
| tasks | id | | | `[["a1",2,"a1"],["b7",3,"b7"],…]` |
| tasks | start | | 46054.375 | `[[46023.375,2,"a1"],…]` |
| tasks | start | 46054.375 | | `[[46054.375,310,"c3"],…]` |
| tasks | | | | `{"last_row":812,"last_id":"f2"}` |

- `sheet_name` はデータのシート名、`column` は列の見出し。`entries` は `[値, 行番号, 行の ID]` を値の順に並べた JSON（日付は通し番号）。値が空の行は載せない。削除の行は載せる。
- ページは、`from` 以上・`to` 未満の値を受け持ち、すき間なくつながる（空は限りなし）。`from` と `to` が同じページは、その値だけを受け持つ。
- `column` が空の行は、データのシートごとに 1 つ。索引に載せた最後の行を持つ。それより下の行が「まだ索引に無い行」。
- A〜D 列が、どのページを読むかの案内を兼ねる。ページは動かさない。約 10,000 文字を超えたら、値の変わり目で分け、後ろをシートの最後に足す。
- 案内は CacheService にも、短く詰めて置く（7 章と同じ期限・同じ `cache.enabled`。UUID の ID なら、索引 3 つで 5〜6 万行ほどまでが 1 件の上限 100KB に収まる見込み。超えると毎回シートから読み、読み込みが 1 回増える）。古くても、読んだページの `from`・`to` で気づいて読み直すので、結果は変わらない。

### 読む

1. 案内を読む（キャッシュにあれば省く）。
2. 値に当たるページと、最後の行の記録を読む。
3. 載っている行と、索引に載せた最後の行から下を読む。

| 見つけたこと | 扱い |
|---|---|
| ページの `from`・`to` が、探す値を覆っていない | 案内が古い。案内から読み直す（1 回だけ） |
| 行の ID が合い、値も合う | 返す |
| ID は合うが、値が違う・削除の行 | 外す（値を変えた行・消した行・区画を移った行） |
| 行の ID か、最後の行の ID が違う。行がシートの外。ページ・記録が読めない・無い | 索引が合わない。`console.warn` を出して全部を読む。結果は、索引の無い表と同じ |

### 書く

- 行を足すとき: 索引を書かず、ロックも取らない。まだ索引に無い行が 100 行たまったら、足したあとに全員共通のロックを取り、まとめて索引に入れる。ロックが 1 秒で取れない・途中で失敗したときは、次に足すときに入れる（行は書けているので Error にしない）。
- 索引の列の値を変える更新: 全員共通のロックの中で行い、新しい値の項目を、行と同じ 1 回で足す。前の値の項目は残る（読むときに外す）。片づけるのは、索引を作り直すとき。
- 索引の列を変えない更新・削除・区画を移る更新では、索引を書かない。
- 作り直し: DB の準備と `gssdbRebuildIndexes_` が、スクリプトのロックの中で、全部の行から作り直す。`replaceAll` も、書いた行からその表の分を作り直す。表の整理（5.9）は、行を取り除いたシートの分を作り直す。

### 人がシートを直したとき

- いちばん下に行を足す: 索引は合ったまま（まだ索引に無い行として読む）。
- 行を消す・途中に入れる・並べ替える: 索引が合わないと分かったら、全部を読む。結果は正しいが遅いので、`gssdbRebuildIndexes_` で作り直す。
- 索引の列のセルを直接直す: 気づけない。前の値では出てこず、新しい値で探しても見つからない。直したら、`gssdbRebuildIndexes_` で作り直す。
- 途中の行の中身を手で全部消す: `insertMany` の append が、その空の行に書くことがある。足した行の行番号で気づき、索引にも入れる。

### 区画の中の索引

表に `partition` と `indexes` の両方を書くと、区画ごとのシートの中に索引を持つ。API は 5.7 と同じ。

- `sheet_name` は区画のシート名。索引のシートは、その区画があるスプレッドシートのもの（同じスプレッドシートの区画は、1 つの索引のシートを共有する）。
- 区画の列の条件があれば、まず読む区画を選び（9 章）、選んだ区画のそれぞれを索引で読む。無ければ、全部の区画の索引を引く。どちらも、区画がいくつあっても回数は同じ（目録を読むときは、その前に 1 回）。
- 索引が合わない区画があれば、`console.warn` を出して、その区画だけ全部を読む 1 回が増える。
- ID で探すときは、全部の区画の索引を引く（`partitionHint` があれば、その区画だけ）。削除の行だけが見つかったら、ほかの区画に移っていることがあるので、全部の区画の ID 列から探す。
- 区画を移る更新では、索引を書かず、索引のためのロックも取らない。移った行は、行き先の区画の「まだ索引に無い行」になる。
- DB の準備は、区画のあるスプレッドシートごとに索引のシートを用意し、区画ごとに索引を作り直す。区画を別のスプレッドシートに移したら、DB の準備を実行する。

## 11. Sheets API の回数の上限と計測

- Sheets API には、ユーザーごと・1 分あたりの読み込み・書き込みの回数の上限がある（既定はどちらも 60 回）。
- `gssdbWithQuotaWait_(limit, fn)` の中だけ、読み込みと書き込みを別に数え、直近 1 分の回数が limit に達していたら、いちばん古い呼び出しから 1 分たつまで待つ。待った回数と時間を返す。本物の GAS での検証のように、1 人で短い時間に多く呼び続けるときに使う。
- ふだんの Web アプリでは待たない（保存はロックの中なので、待つとほかの人の保存を待たせる）。
- `gssdbWithStats_(fn)` の中だけ、Sheets API の時間・回数・返した行の数と、値をレコードに変える時間を数える（本物の GAS で、表の形・読み方ごとの速さを比べるため）。回数の待ちと一緒に使うときは、`gssdbWithQuotaWait_` の中で呼ぶ（待った時間は Sheets API の時間に入らず、`waitMs` に入る。待ちを除いた時間は `ms - waitMs`）。
- 表の 4 つの形（どれも無い・区画だけ・索引だけ・区画の中の索引）の速さを本物の GAS で比べる計測の関数と、モックでしか確かめていないこと（Sheets API の応答・ロック・キャッシュ・4 つの形の結果と回数）を本物の GAS で確かめる検証の関数は、[bench/](../bench/README.md) にある（使う側には写さない）。

## 12. テスト

- フレームワークのテスト（`test/*.test.js`）は、`node:test` と、メモリ上のモック（`testing/gasMocks.js`）で行う。本物の GAS・スプレッドシートには繋がない。テスト用の定義は、架空の表（`test/fixtures/sampleDb.js`）。
- 使う側のテストは、`require("gss-db/testing")` の `createGasMocks`・`loadGas`・`countCalls`・`plain` を使う。
  - フレームワークが使わないサービス（DriveApp・HtmlService など）のモックは、使う側が `globals` に足す。
  - `loadGas` は、使う側の `src/`（写した `src/gssdb/` を含む）を、clasp が push する順に 1 つのスコープに読み込む。
- 本物の GAS でしか確かめられないこと（Sheets API の本当の応答・ロック・CacheService の上限）は、使う側の検証の関数で確かめる。フレームワークの分は、`bench/verifyShapes.js`（`verifyRun`）で確かめる。
