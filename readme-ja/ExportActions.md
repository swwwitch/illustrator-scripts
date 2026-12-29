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

- Illustrator のスクリプトにはアクションセットを書き出す機能が無いため、Illustrator の環境設定ファイルに保存されたアクションセットを読み出して書き出します。
- 環境設定ファイルにアクションが書き込まれるのは Illustrator を終了したときです。最後に終了したあとで作成・変更したアクションを書き出すには、いったん Illustrator を終了してから実行してください。
- ファイル名に使えない文字は `_` に置き換えます。

### 更新履歴

- v1.0.6（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.2 (2026-09-27) 警告と結果の報告を日英の切り替えに対応
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.5（2026-12-07）アクションセットを書き出せず、毎回警告で終わっていた不具合を修正（Illustrator に app.actionSets が無いため）。環境設定ファイルに保存されたアクションセットを読み出して書き出すように変更
