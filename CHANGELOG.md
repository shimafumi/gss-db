# 版ごとの変更と、使う側に要る対応

新しい版が上。どの版でも、入れた版を `npx gss-db sync` で写す。下の表の「対応」は、それに加えて要るもの。

- **必要**: 使う側の定義・コード・シートのどれかに、対応が要る。
- **場合による**: 「すること」に書いた条件に当てはまるときだけ、対応が要る。
- **なし**: 写すだけでよい。

版は、今の使い方が動かなくなる変更で真ん中の数字を、API を足す変更と直しで最後の数字を上げる（[ADR 0015](docs/adr/0015-breaking-changes-in-minor.md)）。0.4.2 で、それより前の版を、この付け方で付け直した（下の「前の版の番号」）。公開のリポジトリにあるタグは `v0.7.1` から（[ADR 0026](docs/adr/0026-install-from-public-git.md)）。

| 版 | 対応 | すること | 変わったこと |
|---|---|---|---|
| 0.7.1 | 場合による | 前の場所の git の URL で gss-db を入れていれば、`package.json` の URL を `git+https://github.com/shimafumi/gss-db.git#v0.7.1` に直して `npm install` する | リポジトリを GitHub で公開し、ライセンスを MIT にした。動きは変わらない |
| 0.7.0 | 必要 | 管理者が実行する関数を直す。`gssdbSetupSheets_(def, { defaults })` と `gssdbUpgradeDb_(def)` を、`gssdbPrepareDb_(def)` の 1 つにする（前の 2 つは無くなった）。索引のある表・連番の表があれば、`gssdbRebuildIndexes_(def)` を呼ぶ関数も足す。定義に `baseline` を足す: `defaults` に、今の初期値（変更処理で足した・変えた・消した分も反映する）を書く。`upgrades` に処理があれば、`upgradeId` に最後の処理の id を書く（今の形が基準になる）。定義の `adminFunctions` に、作った関数の名前を書く（書かなくても動く）。エラー・警告の文「初期設定（setupSheets）を…」を確かめるテストがあれば直す。push のあとすぐに `gssdbPrepareDb_` を実行する。これより前の版の対応にある「初期設定」「upgradeDb」は、この 1 回で済む | 初期設定とシートの形の変更を 1 つの関数にまとめ、索引の作り直しを別の関数にした。新しいスプレッドシートも、基準の形から変更処理を順に当てて作る。途中で止まってもやり直せる |
| 0.6.3 | なし | | 削除の行をシートから取り除き、索引を作り直す「表の整理」（`gssdbVacuumTable_`）を、メンテナンスの時間に実行できる |
| 0.6.2 | 場合による | テストで、モックが付ける ID（`uuid-0001` など）を直接比べていれば直す（UUIDv7 の形になる）。行を作った時刻を知られたくない相手に ID を見せる表は、足す行に `Utilities.getUuid()` の ID を渡す | gss-db が付ける ID が、作った時刻の順に並ぶ UUIDv7 になり、索引にまとめて入れるときに読み書きするページが減る |
| 0.6.1 | 場合による | 索引のある表の全部か見出し（`headersOf`）を先に読む処理で、Sheets API の回数か読む範囲を確かめるテストがあれば直す（あとの `insertMany` の読み込みが 1 回減り、先に読む回の範囲に索引のシートの範囲が加わる） | 索引のある表の全部か見出しを先に読んであれば、`insertMany` で読み込みが増えない |
| 0.6.0 | 必要 | 索引のある表の定義の `index: { column: "start", key: … }` を `indexes: [{ column: "start" }]` に直す（key は消す。直さないと `gssdbOpen_` で Error になる）。push のあとすぐに、だれも書いていないときに初期設定（`gssdbSetupSheets_`）を実行して索引を作り直す（実行するまでは全部を読むので、正しいが遅い）。索引のある表の Sheets API の回数を確かめるテストを直す。索引の無い表だけなら、写すだけでよい | 索引が、値でも範囲でも ID でも、古い行でも、要る行だけを読む。1 つの表に索引をいくつでも持てる |
| 0.5.4 | 場合による | versioned の表で、区画の列でない列の `readBy` を使っていれば、Sheets API の回数を確かめるテストを直す（1 回から 2〜3 回になる。結果は同じ）。小さい表・同じ実行の中で `readAll`・`get`・`gssdbWriteBatch_` にも使う表は、先に `gssdbLoad_([表])` で全部を読むと、前と同じ回数になる（直さなくても動く） | `readBy` が、区画の列でない列でも要る行だけを読む。複数の条件を渡せる |
| 0.5.3 | なし | | 列の値を指定して、その区画だけを読める（`readBy`）。真偽値の列で区画を分けられる |
| 0.5.2 | なし | | `update`・`updateMany`・`deleteById` の `preload` で、表の全部ではなく、行を指定して読める |
| 0.5.1 | 場合による | 0.4.0〜0.5.0 で、区画の表に `ctx.renameTable` と `ctx.sheetsOf` を続けて呼ぶ形の変更を実行し終えていて、間で `SpreadsheetApp.flush()` を呼んでいなければ、全部の区画のシートに `sheetsOf` の側の変更（見出しの名前など）が入っているか確かめる。入っていなければ、それだけを行う処理を `upgrades` の最後に足して `upgradeDb` を実行する | `renameTable` のすぐあとの `sheetsOf` が古い目録を読むおそれを直した。区画がまだ無い表の `renameTable` が止まらない |
| 0.5.0 | 必要 | すべての表の定義で、`columns` から key が `id`・`version`・`deleted` の列を消す（versioned でない表は `deleted` だけ）。見出しが key と違う名前なら、表の定義の `system` に `deleted: { name: "削除" }` のように書く。直さないと `gssdbOpen_` で Error になる。シートとデータは変えなくてよい | gss-db が使う列を `system` に分けた。連番の ID を選べる。数値の ID で探すのが速くなる |
| 0.4.2 | 場合による | 版のタグ `v4.0.0`・`v4.1.0` で gss-db を入れていれば、`v0.4.2` のように 0. で始まる版のタグに直す（前のタグは消した） | 版の番号を付け直した |
| 0.4.1 | なし | | `sync` が、上げた版の間に要る対応を出す |
| 0.4.0 | 必要 | push のあとすぐに `upgradeDb` を実行する。隠しシートの名前・見出し・値を直接使うコード・数式を直す | gss-db が作るシートの名前を英語にする |
| 0.3.0 | 必要 | versioned の表の定義に `onInsert`・`onUpdate` などを足す（足さないと、Error にならずに作成日時などが入らなくなる） | 作成日時などは表の定義の関数で入れる |
| 0.2.2 | なし | | 写しをコミットしない形でも使える |
| 0.2.1 | 場合による | 索引のある表に、複数のキーにまたがる行をまとめて足したことがあれば、初期設定を実行して索引を作り直す | 1 回で足した行の索引の行を直した |
| 0.2.0 | 場合による | versioned の表の定義に `cached: true` を書いていれば外す（残すと Error）。区画の表に `rowHint` を渡していれば、`partitionHint` も渡す（渡さないと遅くなることがある）。区画の表のレコードを丸ごと比べるテストは、`_partition` を除いて比べる。テストでモックのシートの行数より下の行を読んでいれば直す（Error になる） | versioned の表はキャッシュしない。区画のキーを rowHint と一緒に渡す |
| 0.1.3 | なし | | 区画の中の索引 |
| 0.1.2 | なし | | 索引 |
| 0.1.1 | なし | | 区画と目録 |
| 0.1.0 | 必要 | すべての表の定義に削除の列を足し、push のあとすぐに初期設定を実行する | 論理削除 |

## 版を飛ばして上げるとき

途中の版を 1 つずつ入れなくてよい。前の版より新しく、入れる版以下の節を、古い順（下から上）に見る。

1. 新しい版を入れて `npx gss-db sync` で写し、定義・コード・テストの対応を、古い版の分から順にすべて行う。
2. push のあとすぐに、管理者が DB の準備（`gssdbPrepareDb_`）を 1 回実行する。0.6.3 までの版の対応にある「初期設定」と「`upgradeDb`」は、どちらもこれで済む。

## 0.7.1（公開と MIT ライセンス）

API と動きは変わらない。

- リポジトリを GitHub で公開した（[ADR 0026](docs/adr/0026-install-from-public-git.md)）。前の場所の git の URL で入れていれば、`git+https://github.com/shimafumi/gss-db.git#v0.7.1` に直して `npm install` する。
- ライセンスを MIT にした（[ADR 0027](docs/adr/0027-mit-license.md)）。`sync` で写す `src/gssdb/version.js` に、ライセンスの文が入る。消さずに残す。

## 0.7.0（DB の準備と索引の作り直し）

管理者が実行する関数を、目的ごとの 2 つにした（[ADR 0025](docs/adr/0025-prepare-db.md)）。

| 関数 | いつ実行するか | すること |
|---|---|---|
| `gssdbPrepareDb_(def, { spreadsheet })` | 新しいスプレッドシートを使い始めるとき・push のあと | 基準のシートと初期値（新しいスプレッドシートだけ）・シートの形とデータの変更・足りないシートと列の追加・番号の記録と索引の作り直し・キャッシュを消す |
| `gssdbRebuildIndexes_(def, { spreadsheet })` | 人がシートの行を直接直したあと | 番号の記録と索引の作り直しだけ |

**動かなくなるもの**: `gssdbSetupSheets_`・`gssdbUpgradeDb_`（無くなった）と、初期値を渡す `defaults`（定義の `baseline.defaults` に移した。`gssdbPrepareDb_` に渡すと Error）。

```js
// 前
function setupSheets() { return gssdbSetupSheets_(DB_DEF, { defaults: DB_DEFAULTS }); }
function upgradeDb() { return gssdbUpgradeDb_(DB_DEF); }
// 後
function prepareDb() { return gssdbPrepareDb_(DB_DEF); }
function rebuildIndexes() { return gssdbRebuildIndexes_(DB_DEF); }
// 定義
baseline: {
  upgradeId: "20261210-1000-rename-xxx",   // upgrades の最後の id（upgrades が空なら、この行は要らない）
  defaults: DB_DEFAULTS,                   // 今の初期値
},
adminFunctions: { prepareDb: "prepareDb", rebuildIndexes: "rebuildIndexes" },   // エラー・警告の案内に、この名前が出る
```

- 新しいスプレッドシートは、基準（`baseline`）の形から、それより後の `upgrades` を順に当てて作る（前は、今の形で作り、変更処理はすべて実行済みにしていた）。初期値の追加・変更・削除を変更処理に書けば、新しいスプレッドシートにも入る。
- 次に変更処理を足すときは、その前に、今の `tables` を `baseline.tables` に写す（[docs/design.md](docs/design.md) の 8 章）。
- 初期値は、新しいスプレッドシートだけに書く（前は、今あるスプレッドシートでも空の表に書いた）。今あるスプレッドシートに初期値のある表を足すときは、変更処理で `ctx.createTable` を使う。
- `ctx.sheetsOf` に、表のキーのほかに、シート名も渡せる。これから書く処理では、その時点のシート名を渡す。
- 今あるシートとデータは変えなくてよい。`upgrades` の書き方と、実行済みの記録も、そのまま使える。
- `gssdbPrepareDb_` は、実行していない変更処理があると、止まらずに実行する（前の初期設定は、何もせずに止まった）。変更処理が失敗したら止まり、列の追加から先は行わない。
- 途中で止まったら、もう一度実行する。
- 結果の行の順と文が変わった。結果を比べるテストがあれば直す。
- 0.6.3 までの版で、新しいスプレッドシートの初期設定が途中で止まったままのものは、この版でも、変更処理が未実行と見なされる。gss-db が作ったシートをすべて消してから実行する。

## 0.6.3（表の整理）

`gssdbVacuumTable_(def, 表のキー)` を足した（[ADR 0024](docs/adr/0024-vacuum-table.md)）。削除の列が true の行をシートから取り除いて詰め、索引のある表は索引を作り直す。今の使い方は変わらない。

- 使うときは、アプリの利用を止めて、管理者が実行する。手順は [docs/adoption.md](docs/adoption.md) の 10 章。
- 取り除いた行は戻せない。区画を移って残った行だけでなく、消した行も対象になる。
- 先に `{ dryRun: true }` で、取り除く行の数を確かめられる。

## 0.6.2（ID を UUIDv7 にする）

`gssdbNewId_` と、ID の無い行に付ける UUID を、UUIDv4 から UUIDv7 に変えた（[ADR 0023](docs/adr/0023-uuid-v7.md)）。書き方は変わらない。

- 今ある行の ID・シート・索引は、変えなくてよい。v4 と v7 は 1 つの表に混ざってよい。
- 100 行に 1 回ほどの、まとめて索引に入れる処理で、ID の索引の読み書きするページが減る。1 行の追加と、ID で探す速さは、ほとんど変わらない。
- ID から、行を作った時刻がミリ秒まで分かる。
- 使う側が ID を作って渡している表（画面で `crypto.randomUUID()` を使うなど）は、渡した ID のまま。同じ効果が要るなら、渡す ID を UUIDv7 にする。
- テスト用のモックの `Utilities.getUuid` は、`uuid-0001` でなく `00000000-0000-4000-8000-000000000001` の形を返す。

## 0.6.1（索引のある表の insertMany の読み込みを減らす）

索引のある表の全部か見出しを先に読んでから `insertMany` を呼ぶと、索引に載せた最後の行の記録だけを読む 1 回が増えていた。記録を、先に読む回と同じリクエストで読むようにした。書き方と結果は変わらない。

- 減るのは、`gssdbLoad_`（`headersOf`・表の全部）・`readAll`・`preload` の表で先に読んであるとき。索引の無い表と同じ回数になる（まとめて索引に入れる回を除く）。
- 索引の案内がキャッシュに無いときは、先に読む回で案内を読み、`insertMany` で記録を読む 1 回が残る（前は 2 回）。
- 索引のある表の全部か見出しを先に読むリクエストに、索引のシートの 1 行（案内がキャッシュに無ければ、案内の列）が加わる。

## 0.6.0（並べた索引）

索引を、キーごとの行番号の下限から、列の値の順に並べたものに置き換えた（[ADR 0022](docs/adr/0022-sorted-index.md)）。`readRange`・`readBy`・`gssdbLoad_`・`get`・`update` などの書き方と、返す行・順は変わらない。索引の無い表の動きと回数も変わらない。

**動かなくなるもの**: 定義の `index`（`gssdbOpen_` で Error）。

```js
// 前
index: { column: "start", key: (v) => monthKey_(v) },
// 後（いくつでも書ける。1 つの { } が 1 つの索引）
indexes: [{ column: "start" }, { column: "taskId" }],
```

- `partition` は変えなくてよい。`gssdbNumberKey_` は、区画のキーのために残る。
- 初期設定が、隠しシート「_gssdb_index」の中身を今の形で作り直す。シートとデータの表は変えなくてよい。
- 索引のある表の、変わったこと:
  - `readRange` は `to` でも絞る。古い範囲でも、範囲の行だけを読む。
  - `readBy`・`gssdbLoad_` の `{ table, by }` も索引を使う。親の行から子の行を引く処理は、その列の索引を足すと、親の新しさ・件数によらず速い。
  - `get` と、`rowHint` の無い・外れた `update` などは、ID が UUID でも、その行だけを読む。
  - `gssdbWriteBatch_` は、読んでいない行の更新を GssdbError にせず、索引でその行だけを読んで版を比べる。
  - 索引の列の値を変える更新は、中で全員共通のスクリプトのロックを取り、読み込みが 1 回増える。関数の `changes`・`onUpdate` が索引の列を変えるときは、`changes` の関数・`guard` が 2 回呼ばれることがある。
  - 行を足すときは、索引を書かず、ロックも取らない。100 行に 1 回ほど、まとめて索引に入れる分だけ時間がかかる。
- 人が索引の列のセルを直接直したときは、初期設定で索引を作り直す（気づけないので、作り直すまで新しい値で見つからない）。

## 0.5.4（readBy で要る行だけを読む・複数の条件）

`readBy`・`gssdbLoad_` が、versioned の表で、区画の列でない列の条件でも、要る行だけを読む（[ADR 0021](docs/adr/0021-read-matching-rows.md)）。今の書き方はそのまま動き、返す行と順も同じ。区画の列だけの条件の、読み方と回数は変わらない。

- 複数の条件を渡せる。すべてに合う行を返す。値が配列なら、どれかに合う行。
  ```js
  gssdbLoad_([{ table: t.SUBTASK, by: { taskId: id, archived: false } }, { table: t.NOTE, by: { taskId: id } }]);
  const subtasks = t.SUBTASK.readBy({ taskId: id, archived: false });   // 読んであるので通信しない
  const some = t.SUBTASK.readBy({ taskId: [id1, id2] });
  ```
- 回数は、いくつの表でも 3 回（見出し・条件の列・合う行）。見出しを読んであれば 2 回。前は、表の全部を読む 1 回だった。
  - 大きな表では速くなる。小さい表では、全部を読む 1 回のほうが速いことがある。その表は、先に `gssdbLoad_([t.TASK])` で全部を読む。
  - 見出しは、先に別の表を読む `gssdbLoad_` の `headersOf` に渡しておけば、回数を増やさずに読める。
- `readBy` のあとも、表の全部を読んだとは扱わない。同じ実行の中で続けて `readAll`・`get`・`gssdbWriteBatch_` を使うと、全部を読む 1 回が増える（前は増えなかった）。大きな表の行を直すときは、`update`・`updateMany` に `rowHint`（`_row`）・`partitionHint`（`_partition`）を渡せば、全部を読まない。
- 読む間に行が動いていたら、1 回だけ探し直し、それでも動いていれば全部を読む。全部を読むのも失敗したら Error にする（欠けた結果は返さない）。ロックの要る・要らないは、[docs/design.md](docs/design.md) の 5.2。

## 0.5.3（値を指定して区画を読む・真偽値の列の区画）

API を足した。今の使い方はそのまま動き、読み込みの回数も変わらない（[ADR 0020](docs/adr/0020-read-by-value.md)）。

- `table.readBy(column, value)`: 列の値が `value` と同じ行を返す。`column` が区画の列なら、その値の区画だけを読む。区画の無い表でも同じ結果になる。
- `gssdbLoad_` に、表の代わりに `{ table, column, value }` を渡せる。いくつかの表のそれぞれの区画を、1 回で読む。
  ```js
  gssdbLoad_([{ table: t.TASK, column: "archived", value: false }, { table: t.NOTE, column: "archived", value: false }, t.PERSON]);
  const tasks = t.TASK.readBy("archived", false);   // 読んであるので通信しない
  ```
- 区画の列に boolean の列を使える（空は false）。削除の列は使えない。`readRange` と索引の列は、boolean では使えないまま。

## 0.5.2（preload で行を指定する）

`update`・`updateMany`・`deleteById` の `preload` に、表のほかに、行の指定（`{ table, id, rowHint, partitionHint }`）を書ける（[ADR 0019](docs/adr/0019-preload-rows.md)）。今の書き方（`preload: [表]`）の動きと、読み込みの回数は変わらない。

- 書いてよいかを、親の 1 行だけで確かめる保存は、書き換えると速くなる（親の表が大きいほど差が出る）。
  ```js
  // 前: タスクの表の全部を読む
  preload: [t.TASK],
  // 後: 親のタスクの行だけを読む。guard の中の t.TASK.get(taskId) は、そのまま使える
  preload: [{ table: t.TASK, id: taskId, rowHint: taskRow, partitionHint: taskPartition }],
  ```
- `readRange` の `preload` は、今までどおり表だけ（行の指定を渡すと Error）。

## 0.5.1（renameTable の直し）

API は変わらない。

- `ctx.renameTable` は、変えた内容を反映してから（`SpreadsheetApp.flush`）返す。すぐあとの `ctx.sheetsOf` が、書き換える前の目録を読むおそれがあった（読むと、区画のシートの一覧が空になり、Error にならずに、そのあとの変更が行われないことがある）。
  - 0.5.0 以前では、使う側が `renameTable` と `sheetsOf` の間で `SpreadsheetApp.flush()` を呼ぶ必要がある。呼んでいるコードは、この版でもそのまま動く（外してもよい）。
  - すでに実行し終えた形の変更は、記録があるのでもう一度は実行されない。上の表の条件に当てはまれば、区画のシートを確かめる。
- 区画の表に区画がまだ 1 つも無いとき、`ctx.renameTable` は「シート「…」がありません」で止まらず、変えるシートが無いことを返す。連番の表なら、採番の記録の表の名前は変える。

## 0.5.0（システムの列を分ける・連番の ID）

gss-db が使う列（ID・版・削除の列）を、表の定義の `system` に分けた（[ADR 0016](docs/adr/0016-system-columns.md)）。`columns` には使う側の列だけを書く。

1. すべての表の定義で、`columns` から key が `id`・`version`・`deleted` の列を消す。versioned でない表で消すのは `deleted` だけ（`id`・`version` という列があれば、使う側の列としてそのまま残す）。
2. 消した列の見出しが key と違う名前なら、`system` に書く。同じ名前なら書かなくてよい。
   ```js
   // 前
   TASK: { sheetName: "tasks", versioned: true, columns: [
     { key: "id", name: "ID", type: "id" },
     { key: "version", name: "版", type: "number" },
     { key: "title", name: "title", type: "text" },
     { key: "deleted", name: "削除", type: "boolean" },
   ] },
   // 後
   TASK: { sheetName: "tasks", versioned: true,
     system: { id: { name: "ID" }, version: { name: "版" }, deleted: { name: "削除" } },
     columns: [{ key: "title", name: "title", type: "text" }] },
   ```
3. 使う側のコード・テストが、定義の `columns` から ID・版・削除の列を探していれば直す。新しく作るシートの列の並びは、ID・使う側の列・版・削除の列の順になる（今あるシートの並びは変わらない）。

シートとデータは変えなくてよい。初期設定・`upgradeDb` の実行も要らない。

- ID の付け方を `system.id.generate` で選べる: `uuid`（既定。前と同じ）・`sequential`（1 からの連番）・`none`（使う側が必ず渡す）。連番を使う手順は [docs/adoption.md](docs/adoption.md) の 9 章（[ADR 0017](docs/adr/0017-sequential-id.md)）。
- `table.reserveIds(count)` と `gssdbNumberKey_(value, size)` が増えた。
- 索引があり、ID が数値の表では、`get` と、`rowHint` の無い `update` などが、近くの行だけを読む（[ADR 0018](docs/adr/0018-find-by-id-with-index.md)）。
- `gssdbWriteBatch_` の追加に ID が無いとき、Error にせず `generate` に従って付けるようになった。

## 0.4.2（版の番号を付け直す）

API は変わらない。

- 版の番号を、今の使い方が動かなくなる変更で真ん中の数字を上げる付け方で、付け直した（下の「前の版の番号」）。前の版のタグ `v4.0.0`・`v4.1.0` は消し、同じコミットに `v0.4.0`・`v0.4.1` を付けた。
- `package.json` で gss-db を版のタグ（`#v4.1.0` など）で入れていれば、`#v0.4.2` のように直して `npm install` する。
- 前の番号を写していても、`npx gss-db sync` は今の番号に読み替える。
- 前の版の隠しシートを直したときの結果の文が「3.x の形から直しました」から「0.3.x の形から直しました」に変わった。

## 0.4.1（sync が要る対応を出す）

API は変わらない。

- `npx gss-db sync` は、前に写した版より新しい版を写したとき、間の版で要る対応（上の表の「必要」「場合による」）を出す。同じ版を写し直したときの出力は変わらない。
- 前の版からの直し方を、docs/adoption.md の 5 章からこのファイルに移した。このファイルと `docs/` は、npm で入れたものにも入る（`node_modules/gss-db/`）。

## 0.4.0（gss-db が作るシートの名前を英語にする）

gss-db が作る隠しシートの名前・見出し・値が、英語の snake_case になった（[ADR 0013](docs/adr/0013-english-snake-case-names.md)）。前の版の隠しシートは、`upgradeDb`・初期設定が最初に今の形に直す。

| シート | 前の版 | 今の版 |
|---|---|---|
| 変更の記録 | 「_DBの更新」: ID・内容・実行日時・実行者 | `_gssdb_upgrades`: `id`・`description`・`applied_at`・`applied_by` |
| 区画の目録 | 「_目録」: 表・区画・スプレッドシート・シート・状態・作成日時。状態は「書ける」「読むだけ」 | `_gssdb_catalog`: `table`・`partition`・`spreadsheet_id`・`sheet_name`・`state`・`created_at`。状態は `writable`・`read_only` |
| 索引 | 「_索引」: シート・キー・行・ID | `_gssdb_index`: `sheet_name`・`key`・`row`・`id` |

1. `npx gss-db sync` で写し、push のあとすぐに、管理者が `upgradeDb`（`gssdbUpgradeDb_`）を実行する。
   - 最初に、前の版の隠しシートの名前・見出し・目録の状態の値を直し、結果に「0.3.x の形から直しました」と出す。区画を別のスプレッドシートに移していれば、そのスプレッドシートの索引のシートも直す。
   - 変更の記録を引き継ぐので、実行済みの変更処理はもう一度実行しない。
   - 初期設定を先に実行しても、同じように直す。
   - 直すまでの間、区画の表・索引のある表の読み書きは GssdbError（初期設定を案内する）になる。ほかの表はそのまま動く。
2. 定義で `upgradeSheetName`・`catalogSheetName`・`indexSheetName` を書いていれば、名前はそのままで、見出し・値だけを直す。前の名前（既定の名前）を書いていたなら、行を消して既定の名前にしてよい（その場合は、名前も直す）。
3. 使う側のコード・数式・手順書で、隠しシートの名前・見出し・値を直接使っているところを直す（目録から区画を集める数式、目録の状態を「読むだけ」にする手順など）。状態は `read_only` にする。
4. テストのモックで、隠しシートの名前・見出しを使っていれば直す（「_目録」→ `_gssdb_catalog` など）。

- 前の版の名前と今の名前の隠しシートが両方あると、何も変えずに GssdbError になる。前の版のシートの行を今のシートに移してから、前の版のシートを消す。
- 形の変更の `ctx` に `renameTable` が増えた。区画の表のシート名も変えられる（[docs/adoption.md](docs/adoption.md) の 8 章）。
- 変更の記録のシートがあれば、定義の最初の表のシートが無くても、今あるスプレッドシートとして扱うようになった（最初の表の名前を変える変更の前に、初期設定が新しいスプレッドシートと取り違えないため）。
- 使う側の表のシート名・見出しは変わらない。英語にするなら [docs/adoption.md](docs/adoption.md) の 8 章の手順で行う（勧めるが、必ずではない）。

## 0.3.0（作成日時などは表の定義の関数で入れる）

versioned の表に要る列が ID（`id`）・版（`version`）だけになり、作成日時・作成者・最終更新日時・最終更新者（`createdAt`・`createdBy`・`updatedAt`・`updatedBy`）に、フレームワークが値を入れなくなった（[ADR 0012](docs/adr/0012-stamps-by-table-hooks.md)）。**定義を直さないと、Error にならずに、これらの列が空のまま・前の値のままになる。**

1. 定義の versioned の表に、前と同じ値を入れる `onInsert`・`onUpdate` を足す。誰がいつ消したかも残すなら `onDelete` も足す（前の版の `deleteById`・`gssdbDeleteRecords_` は、更新日時・更新者を変えなかった）。
   ```js
   const STAMPS = {
     onInsert: (record, { user, now }) => ({
       createdAt: record.createdAt || now, createdBy: record.createdBy || user, updatedAt: now, updatedBy: user }),
     onUpdate: (next, current, { user, now }) => ({ updatedAt: now, updatedBy: user }),
     onDelete: (current, { user, now }) => ({ updatedAt: now, updatedBy: user }),   // 前の版と同じにするなら書かない
   };
   // tables の versioned の表ごとに: { sheetName: "…", versioned: true, ...STAMPS, columns: [...] }
   ```
   - 前の版の `replaceAll` は、更新日時・更新者もレコードの値を優先していた。移行で残したいなら、`onInsert` を `updatedAt: record.updatedAt || now` のように書く（`insertMany` でも同じ式になる）。
   - 定義はトップレベルに値だけを書く決まりのまま。関数の中から、ほかのファイルの関数を呼んでよい。
2. 前と同じく、作成日時などを `update` の `changes` で変えさせないなら、定義の `fixedKeys` に足す（前の版は既定で変えさせなかった）。`onUpdate` などが返す値は、`fixedKeys` の列も書ける。
   ```js
   fixedKeys: ["createdAt", "createdBy", "updatedAt", "updatedBy", /* 前から書いていた列 */],
   ```
3. `onDelete` を足したら、消すところで誰が消したかを渡す: `deleteById(id, { …, user })`、`gssdbDeleteRecords_(targets, user)`（`gssdbWriteBatch_` と同じ時刻にするなら `{ now }` も）。前に `update(id, { deleted: true }, { user })` で消していたところは、そのままでよい（`onUpdate` を呼ぶ）。
4. `npx gss-db sync` で写す。シートの形は変わらないので、初期設定・`upgradeDb` は要らない。
5. テストで、作成日時などの値を確かめていれば、そのまま通ることを確かめる（通らなければ 1・2 の書き漏れ）。

- 4 つの列を持たない versioned の表も作れるようになった（ID・版・削除の列だけでよい）。
- versioned でない表に `onInsert`・`onUpdate`・`onDelete` を書くと、`gssdbOpen_` で Error になる。

## 0.2.2（写しをコミットしない形）

API は変わらない。`sync` は「写したファイルをコミットしてください。」を出さなくなった（[docs/adoption.md](docs/adoption.md) の 1 章の 2 つの形のどちらでも正しい文にした）。

- 写しをコミットする形のままなら、`npx gss-db sync` で写してコミットするだけ。
- 写しをコミットしない形に移るときは、[docs/adoption.md](docs/adoption.md) の 1 章の手順で `.gitignore` と `scripts` を直し、写したファイルを git の管理から外す（`git rm -r --cached src/gssdb`）。

## 0.2.1（1 回で足した行の索引の行）

API は変わらない。前の版では、1 回の書き込み（`insertMany`・`gssdbWriteBatch_`・区画を移る `updateMany`）で複数のキーにまたがる行を足すと、2 つめ以降のキーの索引の行も、足した最初の行を指していた（結果は正しいが、`readRange` で絞れない）。

1. `npx gss-db sync` で写す。
2. 索引のある表に、前の版で複数のキーにまたがる行をまとめて足したことがあれば（初めにまとめて入れた・移行したなど）、だれも書いていないときに初期設定（`gssdbSetupSheets_`）を実行して、索引を作り直す。作り直さなくても結果は正しく、読む量が多いままになるだけ。

## 0.2.0（versioned の表はキャッシュしない）

versioned の表の定義に `cached: true` を書くと、`gssdbOpen_` で Error になる（[ADR 0010](docs/adr/0010-no-cache-for-versioned-tables.md)）。前の版では、更新（`update`・`updateMany`・`deleteById`・`gssdbWriteBatch_`）でキャッシュが消えず、ほかの人の更新が最大 6 時間見えなかった。

1. 定義の versioned の表から `cached: true` を外す。書いていなければ、直すところは無い。
2. 共有して速く見せたい一覧があれば、使う側のリポジトリで、画面に返す DTO を CacheService に短い期限で置く。書き込みの判断（版・guard）には使わない。
3. `npx gss-db sync` で写す。シートの形は変わらないので、初期設定・`upgradeDb` は要らない。残っている古いキャッシュは、読まれずに有効期限で消える。

- versioned でない表の `cached`（省く・`false`）の動きは変わらない。
- 区画の表のレコードに `_partition`（区画のキー）が入るようになり、`update`・`updateMany`・`deleteById` が `partitionHint` を受け取るようになった（[ADR 0009](docs/adr/0009-partition-hint.md)）。`rowHint` を渡しているところでは、画面との受け渡し（DTO）に `_partition` を足し、`partitionHint` に渡す（区画の無い表でも渡しておく。渡さなくても動く）。区画の表で渡さないと、`rowHint` がほかの区画のシートの行数より大きいとき、ID 列から探すので遅くなる。
- 区画の表のレコードを、区画の無い表のレコードと丸ごと比べているテストがあれば、`_row` と同じく `_partition` も除いて比べる。
- `rowHint` の行がシートの行数より下のとき（人がシートの下の空行を消したなど）、Sheets API のエラーにならず、ID 列から探すようになった。
- テストのモック（`testing/gasMocks.js`）の `batchGet` は、シートの行数より下から始まる範囲を読むと、本物と同じく `Range (…) exceeds grid limits` の Error を投げるようになった（前は空の値を返した）。使う側のテストで、モックのシートの行数より下の行を読むもの（大きすぎる `rowHint` を渡すなど）があれば、Error を見込む形か、行数の中を読む形に直す。モックのシートに `deleteRows` も増えた。

## 0.1.3（区画の中の索引）

API を足しただけで、今の使い方はそのまま動く。

- 区画と索引の両方を 1 つの表に書けるようになった（前は Error）。使うときは、[docs/adoption.md](docs/adoption.md) の 7 章の手順で区画の表に索引を足す。
- `gssdbWithStats_` の `stats` に `waitMs`（回数の上限で待った時間）が増えた。
- 区画・索引の無い表の動き・回数は変わらない。区画だけの表・索引だけの表も、回数は変わらない。

## 0.1.2（索引）

API を足しただけで、今の使い方はそのまま動く。

- 索引の無い表の動き・回数は変わらない。
- 索引を使うときは、[docs/adoption.md](docs/adoption.md) の 7 章の手順で今の表に索引を足す。

## 0.1.1（区画と目録）

API を足しただけで、今の使い方はそのまま動く。

- `gssdbWriteBatch_`・`gssdbDeleteRecords_` は、違うスプレッドシートの表にまたがると Error になる（前は Sheets API のエラーだった）。
- シートの形の変更の `run` に、2 つ目の引数 `ctx` が渡る（`ctx.sheetsOf(表のキー)`）。使わなければ直すところは無い。
- 区画を使うときは、[docs/adoption.md](docs/adoption.md) の 6 章の手順で今の表を区画に分ける。

## 0.1.0（論理削除）

行を消さず、削除の列を true にする形に変わった（[design.md](docs/design.md) の 2 章、理由は [ADR 0005](docs/adr/0005-logical-delete.md)）。どの表の定義にも削除の列が要る（無いと `gssdbOpen_` で Error）。

1. 定義のすべての表（versioned の表もマスタも）に、削除の列を足す。見出しの名前は自由に決めてよい。
   ```js
   { key: "deleted", name: "deleted", type: "boolean" },
   ```
   - 表に、意味が同じ業務の「削除」の列がすでにあれば、その列の key を `deleted` にしてよい（true の行は読み込みに出てこなくなる）。意味が違う（例: 「使用中」= 選べないが残す）なら、列を分ける。
   - その列を更新（`update` など）の `changes` で true にしていたら、そのまま動く（その行は読み込みに出てこなくなる）。更新で変えさせたくなければ、定義の `fixedKeys` に `deleted` を書く。
2. `npx gss-db sync` で写し、push のあとすぐに、管理者が初期設定（`gssdbSetupSheets_`）を実行する。シートの右端に削除の列を足す（今ある行は空 = 削除でない）。初期設定を実行するまでは、見出しが足りず GssdbError になる。
3. 使う側のコードを見直す。
   - 自分で削除の行を飛ばしていた処理（`readAll` のあとに削除の列で除くなど）は要らない。
   - `deleteById` は行を消さず、削除の列を true にして版を上げる（更新日時・更新者は変えない）。戻り値に `record`（消した行）が入る。`rowHint` も渡せる（合っていれば、読み込み 1 回で消せる）。誰が消したかを残したいときは、`update(id, { deleted: true }, { user })` で消す。
   - `gssdbDeleteRecords_` は行を消さず、削除の列を true にする（versioned の表は版も上げる）。行を消したあとに行番号がずれることを見越した処理（読み直しなど）は要らない。
   - 消した行は、API では戻せない（読み込みにも ID の探し直しにも出てこない）。戻すときは、人がシートで削除の列を外す。
   - 人がシートで行を消す運用は、そのまま続けられる。削除の列に印を付けて消す運用にするかは、使う側で決める。
4. テストのモックで作ったシート・期待する値（列の数・見出し）に、削除の列を足す。

## 前の版の番号

0.4.2 より前の版は、今と違う付け方（動かなくなる変更で最初の数字を上げる）で番号を付けていた。写した `src/gssdb/version.js` に前の番号が残っていても、`npx gss-db sync` は今の番号に読み替えて、要る対応を出す。

| 前の番号 | 今の番号 |
|---|---|
| `4.1.0` | 0.4.1 |
| `4.0.0` | 0.4.0 |
| `3.0.0` | 0.3.0 |
| `2.1.0` | 0.2.2 |
| `2.0.1` | 0.2.1 |
| `2.0.0` | 0.2.0 |
| `1.3.0` | 0.1.3 |
| `1.2.0` | 0.1.2 |
| `1.1.0` | 0.1.1 |
| `1.0.0` | 0.1.0 |
| `0.1.0`（最初の版） | 0.0.1 |
