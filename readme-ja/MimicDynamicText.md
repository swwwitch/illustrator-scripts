# エリア内文字を改行ごとのポイント文字に分割

[![Direct](https://img.shields.io/badge/Direct%20Link-MimicDynamicText.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/MimicDynamicText.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/MimicDynamicText.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- エリア内文字をポイント文字に変換し、改行ごとに分割して個別に再配置するIllustrator用スクリプトです。
- 最終的にポイント文字を連結してエリア内文字に戻すことで、より柔軟な再編集が可能になります。

### 主な機能

- エリア内文字をポイント文字に変換
- 改行ごとに分割してポイント文字フレームを生成
- 複数のテキストフレームを連結して再構築
- 再びエリア内文字に変換して自動行送りを設定
- 日本語／英語インターフェース対応

### 処理の流れ

1. エリア内文字が選択されているか確認
2. ポイント文字に変換後、改行で分割し再配置
3. 分割されたテキストフレームを連結
4. エリア内文字に再変換して調整

### 更新履歴

- v1.0.5（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0 (20250618) : 初期バージョン
- v1.0.1 (20250618) : エリア内文字へ戻す処理を追加
- v1.0.2 (20260919) : 使っていない関数を削除（動作は変わらない）
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）

---
- v1.0.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
