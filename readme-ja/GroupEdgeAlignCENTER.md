# 選択の端または中心を上下左右中央に揃える

[![Direct](https://img.shields.io/badge/Direct%20Link-GroupEdgeAlignCENTER.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/single-function/GroupEdgeAlign-7/GroupEdgeAlignCENTER.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/GroupEdgeAlignCENTER.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択されているオブジェクト群の端または中心を取得し、上下左右中央に揃えます。

揃え先は、アクティブアートボードの端、または条件に合うガイドです。整列方向はファイル名から自動判定されます。

### 主な機能

- `USE_GUIDES` が true のとき、指定方向に対応するガイドを探索し、`GUIDE_SEARCH_MODE` の条件に従って最適なガイドへスナップ
- 該当するガイドが無い場合はアートボード端に揃える
- `USE_GUIDES` が false のときは常にアートボード端に揃える

### 使い方

1. 揃えたいオブジェクトを選択します。
2. スクリプトを実行します。

### 注意点

- 中央揃え（左右中央／上下中央／上下左右中央）ではガイドを使わず、常にアートボード中央に揃えます。
- ダイアログで方向を選びたい場合は GroupEdgeAlign.jsx を使用してください。

### 更新履歴

- v1.0.6（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0 (2025-04-06)
- v1.0.2 (2026-09-27) : 警告メッセージを英語環境にも対応。GUIDE_SEARCH_MODE の指定が不正なとき、ガイドが無くても警告するように変更
- v1.0.3 (2026-09-29) : クリップグループの範囲をマスクで測るようにした（グループの中のクリップグループも、隠れた部分を含めない）
- v1.0.4（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.5（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
