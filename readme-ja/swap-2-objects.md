# 2つのオブジェクトの中心位置を入れ替える

[![Direct](https://img.shields.io/badge/Direct%20Link-swap--2--objects.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/swap-2-objects.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/swap-2-objects.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択した 2 つのオブジェクトの中心位置を入れ替えます。
- 通常のオブジェクトは `visibleBounds`、クリップグループはマスクパスの `geometricBounds` を基準にします。

### 使い方

1. 入れ替えたい 2 つのオブジェクトを選択する
2. スクリプトを実行する

### 注意点

- 選択が 2 つでないときは警告を表示します。

### 更新履歴

- v1.1.5（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0 (20250802): 初版
- v1.1 (20250802): クリップグループのマスクパスを基準にするよう対応
- v1.1.2 (20260927): 英語環境ではアラートを英語で表示。文字ツールで文字を選択しているときは実行せずにアラートを表示するよう修正
- v1.1.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.1.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
