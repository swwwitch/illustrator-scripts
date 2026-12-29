# 各行に自動行送りを設定

[![Direct](https://img.shields.io/badge/Direct%20Link-ApplyLeadingPerTextFrameAUTO.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/ApplyLeadingPerTextFrameAUTO.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ApplyLeadingPerTextFrameAUTO.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択された各テキストフレームの各行に、自動行送り（autoLeading）を設定します。

### 使い方

1. 対象のテキストフレームを選択します。
2. スクリプトを実行します。

### 注意点

- テキストの一部（TextRange）を選択している場合は、その親のテキストフレームに正規化して処理します。
- 自動行送りを有効にするだけで、フォントサイズの調査は行いません。
- 割合を指定したい場合は ApplyLeadingPerTextFramePalette.jsx を使用してください。

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0
- v1.0.1 (2026-09-19) : 内部の命名を整理（動作は変わらない）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
