# 選択したパスを黒の実線に設定

[![Direct](https://img.shields.io/badge/Direct%20Link-SetBlackStroke.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/SetBlackStroke.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SetBlackStroke.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択したパスの塗りをなしにし、線を黒の実線に設定します。
- 線幅は、環境設定の［キー入力］の値で切り替えます。
- グループ・複合パス・クリップグループの中のパスも処理します。

### 主な機能

- 線の色：黒（CMYK ドキュメントは K100、RGB ドキュメントは R0 G0 B0）
- 線の種類：実線（破線を解除）
- 線端：線端なし
- 角の形状：マイター結合
- 不透明度：100%

［キー入力］の値と線幅の対応は次のとおりです。

- 0.1mm → 0.25mm
- 1px → 1px
- 10px → 2px
- それ以外 → 0.25pt

### 使い方

1. 対象のパスを選択する（グループのままで可）
2. スクリプトを実行する

### オプション

- ［キー入力］の値と線幅の組み合わせは、スクリプト冒頭の「ユーザー設定」の `KEY_INCREMENT_STROKE_WIDTHS` で変えられます。
- どれにも当たらないときの線幅は `DEFAULT_STROKE_WIDTH` で変えられます。

### 注意点

- テキスト・シンボル・配置画像は対象外です。
- ロック・非表示のオブジェクトとクリッピングマスクは変更しません。
- ドキュメントが開かれていない場合、選択がない場合、線を設定できるパスがない場合は、アラートを表示して終了します。

### 更新履歴

- v1.0.1（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0（2026-12-24）初版
