# 現在の行送りから行送り％を逆算

[![Direct](https://img.shields.io/badge/Direct%20Link-AutoLeadingCalc.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/AutoLeadingCalc.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AutoLeadingCalc.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したテキストの「現在の行送り（絶対値）」とフォントサイズから行送り％を逆算し、
それを自動行送り量（％）として設定して常に自動行送りにするスクリプトです。
TypeBasicsPalette.jsx の「自動計算」ボタンの機能だけを抜き出した単独スクリプトで、
ダイアログやパレットは表示せず、実行するとその場で選択中のテキストへ適用します。
グループ内のテキストやテキスト編集モードの範囲選択にも対応します。

### スクリプト情報

- バージョン: v1.0.2

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.1 (2026-09-19) : ラベル取得の関数名を getLabel() にそろえた（動作は変わらない）
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
