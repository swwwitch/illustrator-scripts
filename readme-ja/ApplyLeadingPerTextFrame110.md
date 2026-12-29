# 行頭の文字サイズを基準に行送りを再計算（110%）

[![Direct](https://img.shields.io/badge/Direct%20Link-ApplyLeadingPerTextFrame110.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/ApplyLeadingPerTextFrame110.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ApplyLeadingPerTextFrame110.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択された各テキストフレームの各行について、行頭数文字のフォントサイズを基準に行送りを再計算して適用します。

行送りは110%に固定されます。

### 使い方

1. 対象のテキストフレームを選択します。
2. スクリプトを実行します。

### 注意点

- テキストの一部（TextRange）を選択している場合は、その親のテキストフレームに正規化して処理します。
- 行送りの値そのものではなく、自動行送りの値（％）を変更して調整します。

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0
- v1.0.1 (2026-09-19) : 内部の命名を整理（動作は変わらない）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
