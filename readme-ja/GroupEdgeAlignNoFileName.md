# 選択の端または中心を指定方向に揃える（方向をコード内で指定）

[![Direct](https://img.shields.io/badge/Direct%20Link-GroupEdgeAlignNoFileName.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/single-function/GroupEdgeAlignNoFileName.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/GroupEdgeAlignNoFileName.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択されているオブジェクト群の端または中心を、`ALIGNMENT_SIDE` で指定した方向へ揃えます。GroupEdgeAlign.jsx からファイル名による方向判定を外した版です。

### 主な機能

- 方向は `left` / `right` / `top` / `bottom` / `CENTER_X` / `CENTER_Y` / `CENTER`（既定は `right`）
- `USE_GUIDES` が true のとき、条件に合うガイドへスナップ

### 使い方

1. 揃えたいオブジェクトを選択します。
2. スクリプトを実行します。

### 注意点

- 中央揃えではガイドを使わず、常にアートボード中央に揃えます。

### 更新履歴

- v1.0.6（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0 (2025-04-06)
- v1.0.2 (2026-09-27) : 警告メッセージを英語環境にも対応。GUIDE_SEARCH_MODE の指定が不正なとき、ガイドが無くても警告するように変更
- v1.0.3 (2026-09-29) : クリップグループの範囲をマスクで測るようにした（グループの中のクリップグループも、隠れた部分を含めない）
- v1.0.4（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.5（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
