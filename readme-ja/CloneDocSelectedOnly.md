# 選択オブジェクトだけを残した複製ドキュメントを作成

[![Direct](https://img.shields.io/badge/Direct%20Link-CloneDocSelectedOnly.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/document/CloneDocSelectedOnly.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CloneDocSelectedOnly.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択オブジェクトのみを残した複製ドキュメントを作成するIllustrator用スクリプトです。
- 元ドキュメントを一時保存後、不要なオブジェクトを削除して新しいドキュメントを生成します。

### 主な機能

- 選択オブジェクトのみを保持した複製ドキュメント作成
- 非表示・非選択オブジェクトの削除
- ロックアイテム削除オプション
- 日本語／英語インターフェース対応

### 処理の流れ

1. アクティブドキュメントと選択オブジェクトを確認
2. 一時ファイル名を生成してドキュメントを保存
3. 複製ドキュメントを開く
4. 非選択オブジェクトや非表示アイテムを削除
5. 必要に応じてロックアイテムを削除

### 紹介記事

https://note.com/dtp_tranist/n/nb71dac0648f4

### 更新履歴

- v1.0.7（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0 (20231226) : 初版リリース
- v1.0.1 (20250702) : 処理微調整
- v1.0.2 (20260919) : 内部の命名を整理（動作は変わらない）
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-10-18）対象アプリを Illustrator に変更。選択していないオブジェクトが残る・選択したものまで消える不具合を修正し、サブレイヤーとグループの中にも対応
- v1.0.5（2026-10-18）未保存の変更があるときの警告文を実状に合わせた。元が PDF・EPS でも一時ファイルを Illustrator 形式（.ai）で保存するようにした

---
- v1.0.6（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
