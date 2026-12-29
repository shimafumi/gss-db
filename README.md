# gss-db

Google Apps Script（GAS）で、スプレッドシートを DB にして読み書きするフレームワーク。

- 表（1 行目が見出しのシート）を、見出しの名前で引いて読み書きする。版での排他・ロック・まとめて読む・全部書くか何も書かないかの書き込み・マスタのキャッシュ・シートの形の変更（migration）を持つ。
- 読み書きは Sheets API で行う。API はシートの性質に合わせる（読む表を決めて 1 回で読む → 変更をまとめる → 版を確かめて 1 回で書く）。
- GAS のライブラリではない。ソースを使う側の `src/gssdb/` に写して、使う側のコードと一緒に clasp で push する。

## 準備

Node.js 22 以上。

```
npm install
```

## コマンド

このリポジトリの直下で実行する。

```
npm test            # ユニットテスト（node --test。examples/ のテストも流す。本物の GAS には繋がない）
npm run typecheck   # 型のチェック（tsc。src/・examples/・bench/ の JavaScript と JSDoc。ビルドはしない）
npm run bench:build # 計測・検証の関数を bench/build/ に集める（本物の GAS で確かめ、表の形ごとの速さを比べる。bench/README.md）
```

## 使う側に入れる

使う側のリポジトリの直下で実行する。手順は [docs/adoption.md](docs/adoption.md)。

```
npm install --save-dev git+https://github.com/shimafumi/gss-db.git#v0.7.1
npx gss-db sync
```

## 構成

| 場所 | 内容 |
|---|---|
| `src/gssdb/` | フレームワークの本体（使う側に写すもの） |
| `testing/` | 使う側のテストの部品（GAS のモック・ソースの読み込み）。`require("gss-db/testing")` |
| `bin/gss-db.js` | 使う側に写す・確かめるコマンド（`npx gss-db sync`・`check`） |
| `test/` | テスト（`fixtures/sampleDb.js` は架空の表の定義） |
| `examples/` | 使う側のアプリの書き方の見本（架空のアプリ。使う側には写さない） |
| `bench/` | 本物の GAS で、表の形（区画・索引）ごとの速さを比べる計測の関数と、モックと同じに動くかを確かめる検証の関数（使う側には写さない。`bench/build/` は git に入れない） |
| `docs/` | ドキュメント |

## ドキュメント

| 文書 | 内容 |
|---|---|
| [docs/design.md](docs/design.md) | 設計と API |
| [docs/adoption.md](docs/adoption.md) | 使う側のプロジェクトに入れる手順 |
| [CHANGELOG.md](CHANGELOG.md) | 版ごとの変更と、使う側に要る対応（版を上げるときに読む） |
| [examples/equipment-loan/](examples/equipment-loan/README.md) | サンプル: 定義・エンティティ・DTO・リポジトリ・画面から呼ぶ関数・テスト |
| [bench/README.md](bench/README.md) | 計測・検証の関数と、本物の GAS で実行する手順 |
| [docs/adr/](docs/adr/README.md) | なぜそう決めたか |
| [CLAUDE.md](CLAUDE.md) | このリポジトリで開発するときの決まり |

## ライセンス

[MIT](LICENSE)
