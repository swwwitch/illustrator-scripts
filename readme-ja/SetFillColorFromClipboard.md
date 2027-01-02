# クリップボードのRGB値を塗り色に設定

[![Direct](https://img.shields.io/badge/Direct%20Link-SetFillColorFromClipboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/SetFillColorFromClipboard.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SetFillColorFromClipboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

「204,225,179」のようにコピーしたRGB値を、ドキュメントの塗り色に設定します。ダイアログボックスは出ません。

### 主な機能

- カンマ区切りのRGB値（0〜255、小数も可）を読み取る
- 設定するのは、これから描くオブジェクトに使われる塗り色
- 実行後に、選択を元に戻す

### 使い方

1. Webページや表計算ソフトなどで、RGB値をコピーする
2. Illustrator でスクリプトを実行する

### 注意点

- コピーするのは、RGB値だけが書かれたテキスト1つにしてください
- 文字の編集中は実行できません
- 値を読むために一時的にペーストするので、実行後のクリップボードの中身は Illustrator のテキストオブジェクトに変わります

### 更新履歴

- v1.0.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.2（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.0（2026-09-23）初期バージョン
