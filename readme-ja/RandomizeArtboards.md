# アートボードをランダムな順序でグリッドに並べ替え

[![Direct](https://img.shields.io/badge/Direct%20Link-RandomizeArtboards.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/RandomizeArtboards.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RandomizeArtboards.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

すべてのアートボードを、指定した列数のグリッドへランダムな順序で並べ替えます。

### 使い方

1. 対象のドキュメントを開きます。
2. スクリプトを実行します。

### 注意点

- 列数は `GRID_COLUMNS`（既定 4）、アートボード間の余白は `ARTBOARD_GAP`（既定 100 pt）で変更します。
- ドキュメントが開かれていない場合は警告を表示して終了します。

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.1 (2026-09-27) 警告を英語表示に対応。設定の定数名を `GRID_COLUMNS` / `ARTBOARD_GAP` に変更
- v1.0
