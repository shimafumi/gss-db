# CLAUDE.md（gss-db）

gss-db（このリポジトリ）で開発するときの決まり。

- 入口: [README.md](README.md)、設計と API: [docs/design.md](docs/design.md)、使う側に入れる手順: [docs/adoption.md](docs/adoption.md)

## 公開のリポジトリとしての決まり

- 機能の要望は、一般化してから設計・実装する。どのアプリでも使える形・名前にし、要望のもとになったアプリの業務の言葉（表・列・画面の名前）を持ち込まない。
- 特定の会社・プロジェクト・個人が分かる名前、メールアドレス、公開していない URL・ホスト名・パス、認証情報を、コード・テスト・ドキュメント・ADR・コメント・コミットメッセージのどこにも書かない。
- このリポジトリの外のファイルを参照しない（リンクも、文の中での言及も）。
- テストの表は架空のもの（`test/fixtures/sampleDb.js`）にする。実際のアプリの表をそのまま写さない。

## 開発方針

- API はシートの性質に合わせる。SQL・結合・トランザクションのような RDB の書き方のまねはしない（理由は [docs/adr/0001](docs/adr/0001-sheet-shaped-api.md)）。
- 使う側の業務（表の中身・マスタの値・画面）に頼るものを入れない。使う側に頼るところは、定義（`GssdbDef`）で受け取る。
- 区画・索引を使う側のコードを変えずに入れられるよう、シート名・スプレッドシート・行番号を使う側に計算させる API を足さない（[docs/design.md](docs/design.md) の 9 章）。
- 区画の表（`GssdbPartitionedTable`）は、`GssdbTable` と同じ公開メソッドを持つ。`GssdbTable` の公開メソッドを足す・変えたら、区画の表にも足す（`test/partition.test.js` の「区画の無い形と結果が同じ」にも足す）。
- 機能は、使う側で要ることが分かったものから足す（使うあての無い機能を先に作らない）。
- gss-db が作るシートの名前・見出し・値と、見本・テスト・ドキュメントの例の表名・見出しは、英語の snake_case にする（見出しは列の key を snake_case にしたもの。理由は [docs/adr/0013](docs/adr/0013-english-snake-case-names.md)）。メッセージ・コメント・ドキュメントの文は日本語のまま。

## GAS 特有の注意

- `src/` の全ファイルが 1 つのグローバルスコープを共有する（import / export なし）。使う側のファイルとも同じスコープになる。
- 名前の決まり（理由は [docs/adr/0003](docs/adr/0003-names-prefixed-with-gssdb.md)）:
  - 公開する関数は `gssdb` + 名前 + `_`、クラスは `Gssdb` + 名前、定数は `GSSDB_` + 名前。
  - 中だけで使うものは `gssdb_` + 名前 + `_`。`GssdbTable` の中だけで使うメソッドは、末尾を `_` にする。
  - `test/open.test.js` が確かめる。
- ファイルの読み込み順は、パスのアルファベット順（使う側の `filePushOrder` で変わることもある）。トップレベルでほかのファイルのクラス・定数・関数を使わない（`test/open.test.js` が、逆の順でも読み込めることを確かめる）。
- `src/` には `gssdb/` だけを置く（使う側に写すのはこのフォルダ）。
- 表の読み書きは Sheets API で行う。SpreadsheetApp は DB の準備（シートの形の変更を含む）と、区画のシートを作るときだけに使う。

## 版

- `package.json` の `version` と、`package-lock.json` の `version`（先頭と `packages[""]` の 2 か所。`npm install` でそろう）と、`src/gssdb/version.js` の `GSSDB_VERSION` は同じにする（`test/open.test.js` が確かめる）。
- `src/gssdb/` を変えたら、版を上げる（使う側の `npx gss-db check` が、写した版との違いを見つけるため）。
  - API を変えない直し・API を足す（今の使い方はそのまま動く）: 最後の数字。
  - 今の使い方が動かなくなる変更（破壊的変更）: 真ん中の数字（最後の数字は 0 に戻す）。
  - 最初の数字は、管理者が決めたときだけ上げる（理由は [docs/adr/0015](docs/adr/0015-breaking-changes-in-minor.md)）。
- 版を上げたら、使う側の対応が要らない版でも `CHANGELOG.md` に書く（先頭の表の行と、版の節。`test/cli.test.js` が確かめる）。表の「対応」は「必要」「場合による」「なし」のどれか。「すること」は `npx gss-db sync` がそのまま出すので、それだけ読んで分かる文にする（`|` は使わない）。
- 版を上げた変更を `main` に入れたら、タグ `v<版>` を付ける（使う側は、版のタグを指定して入れる）。

## 型のチェック（`npm run typecheck`）

- `tsc` で `src/**/*.js` を JavaScript のままチェックする（`checkJs`、`strict` なし。使う側の tsconfig でもエラー 0 件になるように）。エラー 0 件を保つ。
- 型は JSDoc で書く。共通の型は `src/gssdb/open.js` の `@typedef`。
- JSDoc の `@param` は、引数の順に、すべての引数に書く。

## テスト

- 変更したら、対応するテストを足すか直す。テストは `test/*.test.js`（`node:test`）。`npm test` で流す。
- テストは本物の GAS・スプレッドシートに繋がない。`testing/gasMocks.js` のモックを使う。**src で新しい GAS の API を使ったら、モックに足す**（使う側のテストもこのモックを使う）。
- テスト用の定義は `test/fixtures/sampleDb.js`（架空の表）。準備は `test/helpers/boot.js` の `boot`。
- Sheets API の呼び出しの回数は、速さそのものなので、回数を確かめるテストを置く（`test/calls.test.js`）。
- `examples/` は使う側のアプリの書き方の見本（架空のアプリ）。`npm test`・`npm run typecheck` の対象にしてあるので、API を変えたら一緒に直す。実際のアプリの表・名前を持ち込まない。
- `bench/` は本物の GAS で表の形ごとの速さを比べる計測の関数と、本物の GAS で確かめる検証の関数（架空の表。[bench/README.md](bench/README.md)）。これも `npm test`（`test/bench.test.js`・`test/verify.test.js`）・`npm run typecheck` の対象なので、API を変えたら一緒に直す。モックの動きを変えたら、検証の関数で本物と同じかを確かめる。
- 見つけた不具合を、頼まれずに直さない。あるべき動作が今は失敗することを `assert.throws` で確かめるテストを残し、上に `// 不具合:` と内容を書く（node:test には `test.fail` に当たるものが無いため。直したら `assert.throws` を外し、ふつうのテストに戻す）。

## ドキュメントの書き方

- ドキュメントには今の形だけを書く。経緯は書かず、理由は ADR へのリンクにする（版ごとの変更を書く `CHANGELOG.md` は除く）。
- コメントには「なぜ」だけを書く。「何をしているか」は、名前と JSDoc で分かるようにする。GAS の制約による回避策は、必ずコメントに書く。
- ドキュメントは日本語で書く。

| 置き場所 | 書くこと |
|---|---|
| `README.md` | 入口（準備・コマンド・構成・ドキュメントの一覧） |
| `docs/design.md` | 設計と API の今の形 |
| `docs/adoption.md` | 使う側に入れる手順 |
| `CHANGELOG.md` | 版ごとの変更と、使う側に要る対応 |
| `docs/adr/` | なぜそう決めたか（一覧とひな形は [docs/adr/README.md](docs/adr/README.md)） |
| `CLAUDE.md` | 開発の決まり |

- API を足す・変えたら、`docs/design.md` の 5 章も直す。
- 決めたことを変えるときは、前の ADR を書き換えず、新しい ADR を足して、前の ADR の状態を「置き換え済み（→ NNNN）」にする。
