# 対象レイヤーにテンプレート属性を設定

[![Direct](https://img.shields.io/badge/Direct%20Link-bg--template--only.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/single-function/bg-template-only.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/bg-template-only.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 一時的なアクションを読み込んで実行し、対象レイヤーに「テンプレート」属性（ロック・印刷不可・画像を薄く表示）を設定します。
- 実行後、一時アクションはアンロードされます。

### 使い方

1. 対象のレイヤーをアクティブにする
2. スクリプトを実行する

### 注意点

- ダイアログはありません。
- ON/OFF を切り替えたい場合は ToggleTemplateLayer.jsx を使います。

### 更新履歴

- v1.0.5（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.1 (2026-09-27): エラーメッセージを英語環境では英語で表示
- v1.0.2 (2026-09-28): 一時アクションの読み込み・実行・解除を共通の処理にし、失敗してもアクションセットと一時ファイルが残らないようにした
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
