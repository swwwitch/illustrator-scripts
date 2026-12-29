# 配置順で塗り色を抽出してスウォッチグループに登録

[![Direct](https://img.shields.io/badge/Direct%20Link-SwatchGroupFromSelection.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/SwatchGroupFromSelection.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SwatchGroupFromSelection.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択しているオブジェクトの塗り色を、配置順（左→右、上→下）で抽出してスウォッチグループに登録します。

### 主な機能

- グループ／複合パス／テキストを再帰的に処理
- 線色（ストローク）も対象
- 抽出した色はすべてグローバルカラー（プロセス）として登録

### 使い方

1. 色を抽出したいオブジェクトを選択します。
2. スクリプトを実行します。

### 注意点

- `SwatchGroupFromSelection.jsx` / `SwatchGroupFromSelection-v2.jsx` / `スウォッチグループ.jsx` は同一内容のファイルです。

### 更新履歴

- v1.3.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.3 (2026-01-28)
- v1.3.1 (2026-09-19) : 使っていない関数を削除（動作は変わらない）
- v1.3.2 (2026-09-30) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.3.3 (2026-12-02) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
