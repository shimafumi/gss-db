# 使う側のプロジェクトに入れる

## 1. 入れる

使う側のリポジトリの直下で実行する。

```
npm install --save-dev <gss-db の場所>
npx gss-db sync
```

- `<gss-db の場所>` は、`git+https://github.com/shimafumi/gss-db.git#v0.7.1` のように版のタグを付けた URL（タグがあるのは 0.7.1 から）か、手元のフォルダ（`file:../gss-db`）。
- `sync` は、入れた版の `src/gssdb/` を、使う側の `src/gssdb/` に写す。前の版にしか無いファイルは消す。写した版を 1 行出す。
- 写した `version.js` にあるライセンス（MIT）の文は、消さずに残す。
- `src/gssdb/` は手で直さない。直すときは gss-db のリポジトリで直し、版を上げてから写し直す。
- GAS のプロジェクトで、高度なサービス Sheets を有効にする（`appsscript.json` の `dependencies.enabledAdvancedServices`）。
- `appsscript.json` の `timeZone` と、スプレッドシートのタイムゾーンを同じにする（日付を通し番号で読み書きするため）。
- 写したファイルの扱いは、次の 2 つの形のどちらかにする（[ADR 0011](adr/0011-commit-or-ignore-the-copy.md)）。

### 写しをコミットする形

`npx gss-db sync` のあとに、写したファイルをコミットする。使う側の `npm test` の最初に `gss-db check` を入れる。写したものが入れた版と違えば（手で直した・`sync` し忘れ）止まる。

```json
"scripts": {
  "test": "gss-db check && node --test \"test/**/*.test.js\""
}
```

- 向く: コミットだけで、push したコードが（フレームワークを含めて）分かる。gss-db のリポジトリに繋がらなくても、clone してすぐ clasp push・テストができる。
- 向かない: 版を上げるたびに、写したファイルの大きな差分がコミットに入る。版を上げて `sync` し忘れると、古い写しのまま push することがある（`check` で止める）。

### 写しをコミットしない形

`src/gssdb/` を `.gitignore` に入れ、postinstall・テスト・型のチェック・clasp push の前に、毎回 `gss-db sync` を走らせる。push したコードのフレームワークは、`package-lock.json` にある gss-db のコミット ID で追う（git の URL で入れたとき）。

```
# .gitignore
src/gssdb/
```

```json
"scripts": {
  "postinstall": "gss-db sync",
  "test": "gss-db sync && node --test \"test/**/*.test.js\"",
  "typecheck": "gss-db sync && tsc -p tsconfig.json",
  "push": "gss-db sync && clasp push"
}
```

- 向く: 使う側の差分が小さい。いつも入れた版から写すので、古い写しのまま push しない（`check` は要らない）。
- 向かない: gss-db のリポジトリに繋がらないと `npm install` できず、写しも作れない。

## 2. 版を上げる

```
npm install --save-dev <gss-db の場所（新しい版）>
npx gss-db sync
```

写しをコミットする形では、写したファイルの差分を確かめてからコミットする。写しをコミットしない形では、`package.json` と `package-lock.json` をコミットする（`sync` は postinstall で走る）。

`sync` は、前に写した版より新しい版を写したとき、間の版で要る対応を出す（出るのはその 1 回だけ。前の写しが無いときは出ない）。手順は [CHANGELOG.md](../CHANGELOG.md) に従う。

## 3. 使う

- 定義（`GssdbDef`）を 1 つ書き、表を `gssdbOpen_(定義)` で開く（[design.md](design.md) の 3 章・5 章）。
- 画面・業務のコードは、業務の単位の関数（リポジトリ）からだけ、フレームワークを使う（design.md の 6 章）。書き方の見本は [examples/equipment-loan/](../examples/equipment-loan/README.md)。
- `GssdbError` を、自分のアプリの「利用者に見せてよいエラー」と同じに扱う（画面から呼ぶ関数で、利用者へのメッセージにする）。
- 管理者が GAS エディタ・メニューから実行する入口を、使う側に作る（関数の名前の末尾に `_` を付けない）。
  - DB の準備: `gssdbPrepareDb_(DB_DEF)`。新しいスプレッドシートを使い始めるときと、push のあとすぐに実行する（何度実行してもよい。途中で止まったら、もう一度実行する）
    - 初期値は、定義の `baseline: { defaults }` に書く。使い始めたあとで初期値を足す・変える・消すときと、シート名・見出しを変えるときは、`upgrades` に変更処理を足す（[design.md](design.md) の 8 章）。
  - 索引の作り直し: `gssdbRebuildIndexes_(DB_DEF)`。索引のある表・連番の表の行を、人がシートで直接直したあとに実行する
  - マスタ・目録のキャッシュを消す: `gssdbClearCache_(gssdbOpen_(DB_DEF))`
  - 表の整理: `gssdbVacuumTable_(DB_DEF, 表のキー)`（[10 章](#10-表を整理する削除の行を取り除く)）
- 作った関数の名前を、定義の `adminFunctions: { prepareDb, rebuildIndexes }` に書く。エラー・警告の案内に、その名前が出る。

## 4. テスト

```js
const path = require('node:path');
const { createGasMocks, loadGas, countCalls, plain } = require('gss-db/testing');

const mocks = createGasMocks({ scriptProperties: {} });
const gas = loadGas({ ...mocks.globals, DriveApp: myDriveMock }, { root: path.resolve(__dirname, '..') });
gas.context.prepareDb();   // 使う側の、DB の準備の関数
```

- `createGasMocks` が持つのは、SpreadsheetApp・Sheets・CacheService・PropertiesService・LockService・Session・Utilities・Logger・Date。ほかは使う側が足す。
- `loadGas` は `.clasp.json.example` の `filePushOrder` を先に、残りをパスのアルファベット順に読み込む（clasp と同じ）。

## 5. 前の版からの直し方

版ごとの変更と、使う側に要る対応は [CHANGELOG.md](../CHANGELOG.md) にある。

## 6. 今の表を区画に分ける

増え続ける表（versioned の表）を、区画のキーごとのシートに分ける（[design.md](design.md) の 9 章）。区画の表の API は 1 つのシートの表と同じなので、使う側のリポジトリは変えなくてよい。

1. 区画のキーを決める。キーは、範囲で読む列（例: 開始の日時）の値から作り、値の並びを保つものにする（例: `String(v.getFullYear())`）。その列が空の行は書けなくなるので、空の行が無いかを先に確かめる。
   - 真偽値の列（例: しまった行か）で分けてもよい（空は false になる）。読む処理は `readBy`・`gssdbLoad_` の `{ table, column, value }` に直す（区画を入れる前に直しておいてよい。結果は同じ）。
   - 移った行は前の区画に削除の行として残るので、移しても前の区画を読む量は減らない（[design.md](design.md) の 9 章）。ときどき[表の整理](#10-表を整理する削除の行を取り除く)を実行する。
2. 移す処理を書く。前の 1 つのシートを読む定義（`partition` の無い、今の定義の写し）で読み、区画の表の `replaceAll` で書く。
   ```js
   function migrateWorkLogToPartitions() {   // GAS エディタから実行する（名前の末尾に _ を付けない）
     gssdbWithScriptLock_(() => {
       const before = gssdbOpen_(DB_DEF_BEFORE_PARTITION);   // partition の無い定義
       const after = gssdbOpen_(DB_DEF);                     // partition を足した定義
       after.WORK_LOG.replaceAll(before.WORK_LOG.readAll());  // 削除の行は移さない（移すなら、前のシートを Sheets API で読んで渡す）
     }, 30000);
   }
   ```
   - `replaceAll` は版を 1 にし直し、定義の `onInsert` の値を重ねる（作成日時などを前の値のまま移すには、`onInsert` でレコードの値を優先する。[design.md](design.md) の 3 章）。画面に前の版が残っていると保存が衝突するので、移すのは利用者のいない時間にする。
   - 行が多いと 6 分の上限に当たることがある。そのときは、範囲を分けて `insertMany` で足す処理にする。
3. 定義の表に `partition: { column, key }` を足す。
4. `npx gss-db sync` で写し、push のあとすぐに、管理者が次を実行する。
   1. DB の準備（`gssdbPrepareDb_`）。目録のシート（既定 `_gssdb_catalog`）を作る。
   2. 移す処理。
5. 区画のシートと目録を確かめてから、前の 1 つのシートを消す（または名前を変えて残す）。区画の表の定義の sheetName は、前のシートと同じ名前のままでよい（区画のシートは「sheetName_キー」）。
6. テストのモックで作ったシートを、区画のシートと目録に直す（使う側のテストで DB の準備を流していれば、目録はそこで作られる）。
- 数式でその表を参照していたシート（集計など）は、区画のシートを集める形に直す（削除の列が false の条件を付ける）。
- 過去の区画を書けなくするときは、目録の `state` を `read_only` にして、`gssdbClearCache_(gssdbOpen_(DB_DEF))` を実行する。

## 7. 今の表に索引を足す

大きな表（versioned の表）に、列の値の順に並べた索引を足し、値・範囲・ID で探すときに要る行だけを読む（[design.md](design.md) の 10 章）。シートは 1 つのままで、API も変わらないので、使う側のリポジトリは変えなくてよい。範囲で読む処理が `readRange`、値で探す処理が `readBy`・`gssdbLoad_` の `{ table, by }` になっていれば、そのまま速くなる。

1. 索引の列を決める。`readRange` の列（例: 開始の日時）と、`readBy` の列（例: 親の ID）。ID の索引は自動で付く。索引の列の値を変える更新は、全員共通のロックを取り、読み込みが 1 回増えるので、よく変わる列（並び順など）には付けない。
2. 定義の表に `indexes: [{ column: "start" }, { column: "taskId" }]` を足す。1 つの `{ }` が 1 つの索引。キャッシュする表（`cached: true`）には足せない。区画の表に足すと、区画ごとのシートの中に索引を持つ。
3. `npx gss-db sync` で写し、push のあとすぐに、だれも書いていないときに、管理者が DB の準備（`gssdbPrepareDb_`）を実行する。索引のシート（既定 `_gssdb_index`。隠しシート）を作り、今ある行から索引を作る（区画の表なら、区画のあるスプレッドシートごとに索引のシートを作り、区画ごとに索引を作る）。実行するまでは、索引のシートが無ければ、その表の読み書きが GssdbError になる。シートがあって、その表の索引が無ければ、全部を読む（正しいが遅い。実行ログに警告が出る）。
4. テストのモックで DB の準備を流していれば、索引のシートはそこで作られる。
- 人がその表の行を消した・並べ替えた・索引の列のセルを直接直したときは、`gssdbRebuildIndexes_` で索引を作り直す（行を消した・並べ替えたときは、索引が合わないと分かって全部を読むので、結果は正しいが遅い。実行ログに警告が出る。セルを直したときは気づけないので、作り直すまで新しい値で見つからない）。
- 索引のある表に行を足すときは、100 行に 1 回ほど、まとめて索引に入れる分だけ時間がかかる。

## 8. 表のシート名・見出しを英語にする

RDB に移すときに表名・列名をそのまま使えるよう、シート名・見出しを英語の snake_case にすることを勧める（見出しは列の key を snake_case にしたもの。[design.md](design.md) の 3 章、[ADR 0013](adr/0013-english-snake-case-names.md)）。使う側のコードは列の key で読み書きしているので、key を変えなければ、リポジトリ・画面のコードは変えなくてよい。

1. 表ごとに、新しいシート名と見出しを決める（例: 「作業記録」→ `work_logs`、key が `startAt` の列の見出しは `start_at`）。
2. 定義の `sheetName`・列の `name` を新しい名前にする。
3. 定義の `upgrades` の最後に、前の名前から新しい名前に変える処理を足す。前と後の名前は、処理の中に書く（定義から引かない。あとで定義を変えても、この処理は変えないため）。`baseline.tables` がまだ無ければ、名前を変える前の `tables` をそこに写す（新しいスプレッドシートは、基準の形から変更処理を順に当てて作る。[design.md](design.md) の 8 章）。
   ```js
   const DB_UPGRADES = [
     // …前からある処理
     {
       id: "20261223-1000-english-names",
       description: "表のシート名・見出しを英語にする",
       run: (spreadsheet, ctx) => [
         ...ctx.renameTable("作業記録", "work_logs"),   // 区画の表なら、目録と全部の区画のシートも変える
         ...renameHeaders_(ctx.sheetsOf("work_logs"), { "ID": "id", "開始": "start_at", "削除": "deleted" }),
       ],
     },
   ];

   /** シートごとに、1 行目の見出しを map で変える（使う側に書く） */
   function renameHeaders_(sheets, map) {
     return sheets.map((sheet) => {
       const range = sheet.getRange(1, 1, 1, sheet.getLastColumn());
       range.setValues([range.getValues()[0].map((h) => map[String(h).trim()] ?? h)]);
       return `${sheet.getName()}: 見出しを変えました`;
     });
   }
   ```
   - `ctx.sheetsOf(シート名)` には、その時点のシート名を渡す（`renameTable` のあとなら、新しい名前）。
   - 区画の表は、区画のシート「前の名前_キー」が「新しい名前_キー」になる。人が付けた別の名前の区画のシートは、名前を変えない。区画がまだ 1 つも無ければ、`renameTable` は変えるシートが無いことを返し、`sheetsOf` は空の一覧を返す。
4. `npx gss-db sync` で写し、push のあとすぐに、管理者が DB の準備（`gssdbPrepareDb_`）を実行する。実行するまでは、名前を変えた表の読み書きが GssdbError になる。
5. テストのモックで作ったシート・期待する値（シート名・見出し）を新しい名前にする。
- 数式でその表を参照していたシート（集計など）は、新しいシート名・見出しに直す（シート名を変えると、同じスプレッドシートの数式は自動で追従するが、文字列で書いたシート名・見出しは追従しない）。
- 1 つの処理で全部の表を変えてもよいし、表ごとに処理を分けてもよい。途中で失敗したら、直してから DB の準備をやり直す（名前を変え終えたシートはそのまま続ける）。

## 9. 連番の ID を使う

行の ID を、UUID でなく 1 からの連番にする（[design.md](design.md) の 3 章・5.4）。

向かない表: 送り直しによる二重の登録を、画面で作った ID で防ぎたい表。ID から件数やほかの行の ID を推測されて困る表。

### 新しい表

1. 定義の表に `system: { id: { generate: "sequential" } }` を足す。
2. push のあとすぐに、管理者が DB の準備（`gssdbPrepareDb_`）を実行する。番号の記録のシート（既定 `_gssdb_sequences`。隠しシート）を作る。実行するまでは、その表に足すと GssdbError になる。

- 画面から来る ID は文字列になりやすい。ほかの表の ID を入れる列は `number` にし、比べる前に数値に直す。
- 人がシートに行を足したら、`gssdbRebuildIndexes_` で番号を合わせる。スプレッドシートを複製したときは、記録も一緒に複製されるので何もしなくてよい。

### 今の UUID の表を連番に変える

ID の列に UUID が残っていると、DB の準備が GssdbError で止まる。ID を付け直し、その ID を持つほかの表の列も同じ対応で直す処理を、使う側に書く。

1. 利用者のいない時間に、スプレッドシートの複製を残してから行う。
2. 前の定義（UUID）で、その表と、その ID を持つ表をすべて読む。作った順に並べ、前の ID から新しい番号への対応を作る。
3. 新しい定義を push し、番号の記録のシートを先に作る（ID の列を空にしてから DB の準備を実行するか、別の新しいシートに移す）。
4. 新しい番号を入れたレコードを `replaceAll` で書く（番号の記録も、いちばん大きい ID まで進む）。ほかの表の列も直す。
- `replaceAll` は版を 1 にし直し、削除の行を移さない（[6 章](#6-今の表を区画に分ける)と同じ注意）。
- 画面・メール・ほかのシートに残る前の ID は、引けなくなる。

## 10. 表を整理する（削除の行を取り除く）

削除の行（消した行と、区画を移って前の区画に残った行）をシートから取り除き、索引を作り直す（[design.md](design.md) の 5.9）。読み込みが遅くなってきた表に、メンテナンスの時間に人が実行する。

**取り除いた行は戻せない。** 消した行も、人が足した列の値も無くなる。

使う側に、管理者だけが実行する入口を作る。

```js
function vacuumTaskDryRun() {   // GAS エディタから実行する（名前の末尾に _ を付けない）
  gssdbVacuumTable_(DB_DEF, "TASK", { dryRun: true });   // 結果は実行ログに出る
}
function vacuumTask() {
  gssdbVacuumTable_(DB_DEF, "TASK");
}
```

- 末尾に `_` の無い関数は、`google.script.run` で画面からも呼べる。Web アプリでは、関数の始めで管理者かを確かめる。

1. アプリの利用を止める。
   - 画面から呼ぶ関数と API で、新しい読み書きを断る。
   - 時間で動くトリガーを止める。
   - GAS の実行の一覧で、動いている処理が無くなるのを待つ（1 回の実行は 6 分まで）。
   - シートを直接直している人がいないことを確かめる。
2. スプレッドシートの複製を残す。
3. `vacuumTaskDryRun` で、取り除く行の数を確かめる。戻したい行があれば、ここで戻す。
4. `vacuumTask` を実行する。実行ログに「まだ途中です」と出たら、「整理しました」と出るまで繰り返す。
   - 「読んだあとに変わりました」と出たら、まだ書いている処理がある。1 に戻る。
5. 読み込みを確かめて、利用を再開する。開いたままの画面は、読み込み直してもらう（前の画面から送り直すと、取り除いた ID の行がもう一度足されることがある）。

- 取り除く行のセルを直接指す数式は `#REF!` になる。範囲で参照している数式は、そのまま使える。
