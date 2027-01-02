# テキストは文字サイズを1、それ以外は線幅を0.1減らす

[![Direct](https://img.shields.io/badge/Direct%20Link-AdjustFontSizeOrStroke--1.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AdjustFontSizeOrStroke-1.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AdjustFontSizeOrStroke-1.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したテキストは文字サイズを1、それ以外のオブジェクトは線幅を0.1、環境設定の単位で減らすスクリプトです。[AdjustFontSizeOrStroke](AdjustFontSizeOrStroke.md) の増減違いで、それぞれを別のキーボードショートカットに割り当てて使います。

### 主な機能

- テキストは文字サイズを、環境設定の［単位］の［文字］で 1 減らす（ポイントなら 1 pt、級なら 1 Q）
- サイズが混在するテキストは、文字ごとに今のサイズから変える
- 文字ツールで文字を選択しているときは、その文字だけを変える
- テキスト以外は線幅を、環境設定の［単位］の［線］で 0.1 減らす（ポイントなら 0.1 pt、ミリメートルなら 0.1 mm）
- グループと複合パスは中までたどり、テキストとパスが混ざっていてもそれぞれを変える

### 使い方

1. テキストやパスを選択する
2. スクリプトを実行する（ダイアログボックスは出ません）

### 注意点

- 文字サイズは 5.5〜1296 pt、線幅は 0.1〜1000 pt の範囲で止まります
- もともと 5.5 pt より小さい文字は変えません
- テキストの文字の線幅と、アピアランスで追加した線は変えません
- グループの中のロック・非表示のオブジェクトは変えません
- 量を変えるときは、スクリプト冒頭の `SW_STEP_SIGN`（正負）と `SW_STEP_MULTIPLIER`（倍率）を変えます

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-03）AdjustFontSizeOrStroke の増減違いとして追加
