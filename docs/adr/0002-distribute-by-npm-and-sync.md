# npm で入れ、写すコマンドで使う側の src/gssdb/ に写す

- 日付: 2026-12-22
- 決めた人: 利用者（配り方の選択）、Claude Code（案）
- 状態: 一部置き換え（→ 0011・0026）

## 状況

- GAS のライブラリにはしない（ライブラリを使うスクリプトは、すべてのコードが 1 つのプロジェクトにあるときより遅い。Google のドキュメント）。ソースを使う側の `src/` に写して、clasp で一緒に push する。
- 使う側は、どの版を写したかが分かり、テストではモックとローダーも使えることが要る。

## 決定

- gss-db を npm のパッケージにする（公開はしない。`private: true`）。使う側は、公開していない git の URL か手元のフォルダから `npm install` で入れる。
- `npx gss-db sync` で、入れた版の `src/gssdb/` を使う側の `src/gssdb/` に写す。写したファイルは、使う側でコミットする。
- `npx gss-db check` を使う側の `npm test` に入れ、写したものが入れた版と違えば止める。
- テストの部品（モック・ローダー）は写さず、`require("gss-db/testing")` で使う。

## 理由

- 版が `package.json` に残り、写す・確かめるがコマンド 1 つで済む。
- 写したファイルをコミットするので、clasp push・型のチェック・テストに、ビルドの手順が要らない。フレームワークの変更も、使う側の差分で見える。
- 選ばなかった案:
  - gss-db のリポジトリから写すスクリプトだけにする: 版の管理と、テストの部品の写しが手作業になる。
  - git subtree・submodule: 使う側の git の操作が増える。

## 影響

- `src/` には `gssdb/` だけを置く（写すのはこのフォルダ）。`test/open.test.js` が確かめる。
- `package.json` の `version` と `src/gssdb/version.js` の `GSSDB_VERSION` は同じにする（`test/open.test.js` が確かめる）。
