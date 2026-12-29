# グラフィックスタイル「temp_style」を適用

[![Direct](https://img.shields.io/badge/Direct%20Link-apply--temp--style--or--last.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/apply-temp-style-or-last.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/apply-temp-style-or-last.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択オブジェクトに、既存のグラフィックスタイル「temp_style」を適用します。

### 使い方

1. `temp_style` という名前のグラフィックスタイルを登録しておきます（register-temp-style.jsx で登録できます）。
2. 適用したいオブジェクトを選択します。
3. スクリプトを実行します。

### 注意点

- `temp_style` が存在しない場合は、直前に使ったスタイルを適用します。
- 元アイデア: [@comsk（asa me）さん](https://qiita.com/comsk/items/87161b2b7d2336b161c4)、[Gorolib Design さん](https://gorolib.blog.jp/archives/73930467.html)

### 更新履歴

- v1.1.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.1.0
- v1.1.1 (2026-09-19) : 内部の命名を整理（動作は変わらない）
- v1.1.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.1.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
