# テキストは文字サイズを10、それ以外は線幅を1増やす

[![Direct](https://img.shields.io/badge/Direct%20Link-AdjustFontSizeOrStroke+10.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AdjustFontSizeOrStroke+10.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AdjustFontSizeOrStroke+10.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したテキストは文字サイズを10、それ以外のオブジェクトは線幅を1、環境設定の単位で増やすスクリプトです。[AdjustFontSizeOrStroke](AdjustFontSizeOrStroke.md) の増減違いで、それぞれを別のキーボードショートカットに割り当てて使います。

### 主な機能

- テキストは文字サイズを、環境設定の［単位］の［文字］で 10 増やす（ポイントなら 10 pt、級なら 10 Q）
- サイズが混在するテキストは、文字ごとに今のサイズから変える
- 文字ツールで文字を選択しているときは、その文字だけを変える
- テキスト以外は線幅を、環境設定の［単位］の［線］で 1 増やす（ポイントなら 1 pt、ミリメートルなら 1 mm）
- グループと複合パスは中までたどり、テキストとパスが混ざっていてもそれぞれを変える

### 使い方

1. テキストやパスを選択する
2. スクリプトを実行する（ダイアログボックスは出ません）

### 注意点

- 文字サイズは 5.5〜1296 pt、線幅は 0.1〜1000 pt の範囲で止まります
- テキストの文字の線幅と、アピアランスで追加した線は変えません
- グループの中のロック・非表示のオブジェクトは変えません
- 行送りが自動でないテキストは、行が詰まって見えることがあります
- 量を変えるときは、スクリプト冒頭の `SW_STEP_SIGN`（正負）と `SW_STEP_MULTIPLIER`（倍率）を変えます

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-03）AdjustFontSizeOrStroke の増減違いとして追加
