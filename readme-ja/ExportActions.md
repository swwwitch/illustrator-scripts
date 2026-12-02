# アクションセットを.aiaとして書き出し

[![Direct](https://img.shields.io/badge/Direct%20Link-ExportActions.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/ExportActions.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExportActions.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 登録されているアクションセットを、デスクトップの `Illustrator_Actions` フォルダーへ `.aia` として書き出します。
- フォルダーが無ければ自動で作成します。

### 使い方

1. スクリプトを実行する
2. 書き出したアクションセットの一覧がアラートで表示される

### 注意点

- `app.actionSets` を参照できない Illustrator のバージョンでは実行できません。
- ファイル名に使えない文字は `_` に置き換えます。

### 更新履歴

- v1.0.2 (2026-09-27) 警告と結果の報告を日英の切り替えに対応
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
