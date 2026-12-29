# サンプル: 備品の貸し出し

gss-db を使う側のアプリの書き方の見本。架空の小さなアプリ（備品を登録し、貸し出し・返却を記録する）で、定義・エンティティ・DTO・リポジトリ・画面から呼ぶ関数・テストを一通り揃える。

画面（HTML）は含めない。画面から呼ぶ関数までを置き、テストで確かめる。

## 構成

使う側のプロジェクトの `src/` と同じ形にしてある（本物のプロジェクトでは、ここに `npx gss-db sync` で写した `src/gssdb/` も入る）。

| ファイル | 層 | 内容 |
|---|---|---|
| [src/db/def.js](src/db/def.js) | 定義 | 表の定義（`GssdbDef`）・新しいスプレッドシートの初期値（`baseline`）。トップレベルには値だけを書く |
| [src/domain/item.js](src/domain/item.js) | エンティティ・業務のルール | エンティティの型（JSDoc）と、エンティティを受け取る関数（返却予定日を過ぎたか・貸し出せるか） |
| [src/repo/itemRepo.js](src/repo/itemRepo.js) | リポジトリ | gss-db を使うのはここだけ。DTO の型と、エンティティ → DTO の変換 |
| [src/repo/dateText.js](src/repo/dateText.js) | リポジトリ | 画面との日付の受け渡し（`"yyyy-MM-dd"`） |
| [src/api.js](src/api.js) | 画面・管理者の入口 | `google.script.run` と管理者から呼ぶ関数。例外を `{ ok: false, message }` にする |
| [test/itemRepo.test.js](test/itemRepo.test.js) | テスト | `gss-db/testing` のモックの上で、入口の関数を呼んで確かめる |

```
画面 ──(DTO)── api.js ── repo/（リポジトリ）──(エンティティ = gss-db のレコード)── gss-db
                                  │
                                  └── domain/（業務のルール。シート・gss-db・画面に頼らない）
```

## 表

| 表 | 種類 | 内容 |
|---|---|---|
| `ITEM`（シート `items`。備品） | versioned | `name`（備品名）・`category`（区分）・`holder`（借りている人）・`due_date`（返却予定日）・`note`（備考） |
| `LOAN`（シート `loans`。貸し出し記録） | versioned | `item_id`（備品 ID）・`borrower`（借りた人）・`lent_at`（貸し出し日時）・`due_date`（返却予定日）・`returned_at`（返却日時） |
| `CATEGORY`（シート `categories`。区分のマスタ） | versioned でない（キャッシュする） | `name`（区分）・`active`（使用中）・`sort_order`（並び順） |

このほかに、gss-db が使う列がどのシートにもある: 削除の列 `deleted` と、versioned の表の `id`・`version`。定義の `columns` には書かない（行は消さず、`deleted` を true にする。true の行は読み込みに出てこない）。区分の「使用中」は、このアプリの列（false の区分は一覧に出てくるが選べない）。

## 書き方の決まり

### エンティティ

- gss-db のレコード（ただのオブジェクト）に、JSDoc の `@typedef` で型を付ける。クラスにしない（gss-db はレコードをコピーして返すので、メソッドは残らない）。
- 型を付けるのはリポジトリの `asItem_` などで行う（値は変えない）。
- 業務のルールは、エンティティを受け取って結果を返す関数にし、`domain/` に置く。ルールの関数は、貸し出せない理由を文字列で返す。`GssdbError` にするのはリポジトリ。

### DTO

- 画面に返すものは、リポジトリの `toItemDto_` で DTO にする。
  - Date は `"yyyy-MM-dd"` の文字列にする（`google.script.run` は Date を受け渡せない）。
  - 画面に要らない項目（作成者など）は入れない。
  - 画面で計算する値（返却予定日を過ぎたか）は、DTO に入れて返す。
- 次の保存に使う `version`（`expectedVersion`）と `row`（`rowHint`）・`partition`（`partitionHint`）を DTO に入れる。画面は、保存のときにそのまま返す。`row`・`partition` は場所の手がかりで、画面で計算に使わない。`partition` は区画の表のときだけ入る（この見本の表には区画が無いので、いつも null。あとで区画を入れてもコードを変えずに済むよう、今から受け渡す）。
- 画面から受け取るもの（`NewItemInput`・`LendInput` など）も型を書き、リポジトリで確かめてから gss-db に渡す。

### リポジトリ

- 1 つの関数の中で「読む表を決めて 1 回で読む → 確かめる → 1 回で書く」。

| 関数 | 読み込み | 書き込み |
|---|---|---|
| `listItems_` | `gssdbLoad_([ITEM, CATEGORY])` で 1 回（区分がキャッシュにあれば備品だけ） | なし |
| `addItem_` | `gssdbLoad_([CATEGORY], { headersOf: [ITEM] })` で 1 回（備品は見出しだけ） | `insertMany` 1 回 |
| `saveItem_` | `update` の中で 1 回（`rowHint` が合っていれば） | `update` の中で 1 回 |
| `lendItem_`・`returnItem_` | `gssdbLoad_([ITEM, LOAN])` で 1 回 | `gssdbWriteBatch_` で 1 回（2 つの表を、全部書くか何も書かないか） |

- 書き込みは `gssdbWithScriptLock_` の中で行う。
- 版が違うときは、例外にせず `{ ok: false, conflict: true, item: 最新の DTO }` を返し、画面で最新の内容を見せる。

### 画面・管理者の入口

- 画面から呼ぶ関数は、名前の末尾に `_` を付けない。ほかの関数は、すべて末尾を `_` にする（画面から呼べないように）。
- 例外は投げずに `{ ok: false, message }` で返す。`GssdbError` は、そのメッセージを利用者に見せる。ほかの例外はログに残して、一般的なメッセージにする。
- 管理者の入口（`prepareDb`・`rebuildIndexes`・`clearMasterCache`）を用意する。

画面からは次のように呼ぶ。

```js
google.script.run
  .withSuccessHandler((res) => {
    if (res.ok) showItem(res.item);
    else if (res.conflict) { alert(res.message); showItem(res.item); }
    else alert(res.message);
  })
  .saveItem({ id: item.id, version: item.version, row: item.row, partition: item.partition, name, note });
```

## テスト

gss-db の直下で `npm test` を実行すると、このサンプルのテストも流れる。

本物のプロジェクトでは、テストの準備が次のように変わる。

- `require('gss-db/testing')` を使う。
- `loadGas(globals, { root })` だけで、`src/` を読み込める（写した `src/gssdb/` が入っているため）。

このサンプルは `src/gssdb/` を持たない。そのため、gss-db の `src/` を読み込んでから、サンプルの `src/` を足している。
