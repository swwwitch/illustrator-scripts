# RGB／CMYKの黒をK100に変換

[![Direct](https://img.shields.io/badge/Direct%20Link-ColorToK100Converter.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/path/ColorToK100Converter.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ColorToK100Converter.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- RGB または CMYK で構成された黒を安定した K100 の黒に変換する Illustrator 用スクリプト
- テキスト、パス、スウォッチの塗りおよび線カラーが一括対象

### 主な機能

- RGB 黒（RGB 各値が 39 未満）を K100 に変換
- CMYK の多色ブラック（CMY 全てが 70 以上 または合計が 310 以上）を K100 に変換
- テキストの文字単位での変換対応
- スウォッチカラーも自動変換
- 日本語／英語インターフェース対応

### 処理の流れ

1) テキストの文字単位の塗り・線カラーを変換
2) パス、コンパウンドパスの塗り・線カラーを変換
3) グループ内オブジェクトを再帰的に変換
4) スウォッチのカラー定義を変換

### 更新履歴

- v1.0.5（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0 (2025-06-12) : 初期バージョン
- v1.0.1 (2025-06-15) : 処理構造とコメント整理
- v1.0.2 (2026-09-27) : ドキュメントが開かれていないときのアラートを追加、アラートを英語表示にも対応
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）

### スクリプト情報

- バージョン: v1.0.3
