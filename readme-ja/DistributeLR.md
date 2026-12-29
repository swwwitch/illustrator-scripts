# 左端を固定して右方向に等間隔で再配置

[![Direct](https://img.shields.io/badge/Direct%20Link-DistributeLR.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/single-function/DistributeLR.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/DistributeLR.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 横並びに選択した複数オブジェクトのうち、最も左のものを固定し、それ以降を右方向へ等間隔に再配置します。
- 移動量には環境設定［一般］の「キー入力」の値（`cursorKeyLength`）を使います。

### 使い方

1. 横並びのオブジェクトを 2 つ以上選択する
2. スクリプトを実行する

### 注意点

- `cursorKeyLength` は pt で保持されているため、単位換算は行いません。
- 選択が 2 つ未満のときと、文字ツールで文字を選択しているときは何もしません。

### 更新履歴

- v1.3.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.3.3 (2026-12-02) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.3.2 (2026-09-30) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
