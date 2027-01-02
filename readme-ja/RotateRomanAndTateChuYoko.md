# 縦組み中の欧文回転と、2〜3桁の数字の縦中横を適用

[![Direct](https://img.shields.io/badge/Direct%20Link-RotateRomanAndTateChuYoko.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/RotateRomanAndTateChuYoko.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RotateRomanAndTateChuYoko.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

縦組みのテキストに［縦組み中の欧文回転］を適用し、2〜3桁の半角数字を［縦中横］にします。数字の書き換えなども行うときは [VerticalTextFormatter](VerticalTextFormatter.md) を使います。

### 主な機能

- 選択したテキスト全体に［縦組み中の欧文回転］を適用する
- 2〜3桁の半角数字を探して［縦中横］にする
- グループの中のテキストや、文字ツールで選択した一部の文字にも対応
- 実行後に、選択を元に戻す

### 使い方

1. テキストを選択する（文字ツールで一部の文字を選択してもよい）
2. スクリプトを実行する（ダイアログボックスは出ません）

### 注意点

- 1桁と4桁以上の数字、全角の数字は縦中横にしません
- ロックまたは非表示のテキストは対象外です
- 縦中横にする桁数は、スクリプト冒頭の `TCY_MIN_DIGITS` と `TCY_MAX_DIGITS` で変えられます

### 更新履歴

- v1.0.2（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.1（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.0（2026-10-15）初期バージョン
