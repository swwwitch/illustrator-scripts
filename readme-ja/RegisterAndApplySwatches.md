# 塗りと線のカラーをスウォッチに登録して再適用

[![Direct](https://img.shields.io/badge/Direct%20Link-RegisterAndApplySwatches.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/RegisterAndApplySwatches.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RegisterAndApplySwatches.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択オブジェクト（閉じたパス、テキスト）の塗りおよび線のカラーをスウォッチ（スポットカラー）として登録し、その場で再適用するIllustrator用スクリプトです。
- RGBおよびCMYKカラーをサポートし、既存の同名スウォッチを再利用します。

### 主な機能

- RGB または CMYK カラーのスウォッチ登録
- 同名スウォッチがある場合は再利用
- 塗り・線にスポットカラーを即時適用
- テキストオブジェクトの文字カラーにも対応
- グループや複合パス内のオブジェクトを再帰処理

### 処理の流れ

1. 対象オブジェクトを選択
2. RGB または CMYK カラーを検出
3. スウォッチ名を生成し、既存スウォッチがあれば再利用
4. スポットカラーを作成してオブジェクトに適用

### 更新履歴

- v1.0.5（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0 (20250626) : 初期バージョン
- v1.0.2 (20260927) : アラートを英語表示にも対応
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

---
- v1.0.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
