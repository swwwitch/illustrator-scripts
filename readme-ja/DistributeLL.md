# 左端を固定して左方向に間隔を狭める

[![Direct](https://img.shields.io/badge/Direct%20Link-DistributeLL.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/single-function/DistributeLL.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/DistributeLL.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 横並びに選択した複数オブジェクトのうち、最も左のものを固定し、以降を左方向へ「キー入力」の値ぶんずつ動かして間隔を狭めます。
- DistributeLR.jsx と対になる、間隔を詰める方向のスクリプトです。

### 使い方

1. 対象のオブジェクトを 2 つ以上選択する
2. スクリプトを実行する

### 注意点

- 移動量は環境設定［一般］の「キー入力」（`cursorKeyLength`）です。pt で保持されているため単位換算は行いません。
- 選択が 2 つ未満のときと、文字ツールで文字を選択しているときは何もしません。

### 更新履歴

- v1.3.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.3.3 (2026-12-02) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.3.2 (2026-09-30) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
