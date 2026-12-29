# リポジトリを公開し、使う側は公開の git の URL から入れる

- 日付: 2026-12-29
- 決めた人: 利用者（GitHub で公開すること）、Claude Code（npm のレジストリに出さない形を続ける案）
- 状態: 採用（[0002](0002-distribute-by-npm-and-sync.md) の「公開はしない」と、入れる場所を置き換える）

## 状況

- [0002](0002-distribute-by-npm-and-sync.md) では、gss-db を公開せず、公開していない git の URL か手元のフォルダから入れると決めていた。
- リポジトリを GitHub で公開することにした。

## 決定

- リポジトリを GitHub で公開する。使う側は、公開の git の URL（版のタグを付ける）か手元のフォルダから、`npm install` で入れる。
- npm のレジストリには出さない（`package.json` の `private: true` は、間違えて出すのを防ぐために残す）。
- 公開のリポジトリの履歴とタグは、0.7.1 から始める。
- `sync` で写すこと・`check` で確かめることは、0002・[0011](0011-commit-or-ignore-the-copy.md) のまま変えない。

## 理由

- git の URL で入れれば、今の `npm install` と `sync` の手順が、URL を変えるだけで続けられる。
- レジストリに出すと、名前の確保・公開の権限・公開の手順の管理が増える。要ることが分かってから足す。

## 影響

- 使う側は、`package.json` の gss-db の URL を直して `npm install` する。
- 0.7.1 より前の版のタグは、公開のリポジトリに無い。前の版の変更は `CHANGELOG.md` で分かる。
