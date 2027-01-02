# 選択したオブジェクトをクリップボードの内容で置き換える

[![Direct](https://img.shields.io/badge/Direct%20Link-Paste2Replace.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/Paste2Replace.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/Paste2Replace.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したオブジェクトを、コピーしておいたオブジェクトで1つずつ置き換えます。仮に置いた図形を、アイコンや画像にまとめて差し替えるときに使えます。

### 主な機能

- 元のオブジェクトの長辺に合わせて拡大・縮小し、中心をそろえて置く（縦横比は保つ）
- 複数のオブジェクトを選択していれば、すべてを置き換える
- 複数のオブジェクトをコピーしていれば、位置関係を保ったまま1組として置く
- クリップグループは、マスクの大きさで計算する

### 使い方

1. 置き換えに使うオブジェクトをコピーする
2. 置き換えたいオブジェクトを選択する
3. スクリプトを実行する（ダイアログボックスは出ません）

### 注意点

- 選択にテキストが含まれていると実行しません。テキストも対象にするときは [ReplaceWithPaste](ReplaceWithPaste.md) を使います
- クリップボードが空のときは、元のオブジェクトを消さずに終了します

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.0（2024-10-27）初期バージョン
