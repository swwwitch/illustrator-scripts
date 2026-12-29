# 自動行送り％を10ステップ下げる

[![Direct](https://img.shields.io/badge/Direct%20Link-AutoLeadingStep--10.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/AutoLeadingStep-10.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AutoLeadingStep-10.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したテキストの行送り（表示値）が整数で 1 ステップ大きくなるように、自動行送り量（％）を
逆算して設定するスクリプトです。AutoLeadingCalc.jsx を元にした姉妹スクリプトで、ダイアログや
パレットは表示せず、実行するとその場で選択中のテキストへ適用します。
グループ内のテキストやテキスト編集モードの範囲選択にも対応します。

- 段落ごとに、現在の行送りを表示単位（pt / mm / Q(H) など）に換算し、次の整数を目標にする
  （例：26.124 → 27）
- その整数の行送りになるよう「目標行送り ÷ フォントサイズ × 100」で自動行送り量（％）を逆算し、
  autoLeadingAmount に設定して常に自動行送り（autoLeading=true）にする
- 手動行送りの段落も、現在の見た目の行送りを基準に整数へ丸めたうえで自動行送り化される
- 行送りの基準（leadingType）は仮想ボディの上（TOPTOTOP）に固定する
- テキスト編集中に段落内の一部の文字だけを選択している場合は、その段落全体へ適用する
  （行送り量は段落単位の属性のため）

### スクリプト情報

- バージョン: v1.0.3

### 更新履歴

- v1.0.5（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.2 (2026-09-28) : 文字の単位がフィート／インチのとき、1ステップを1インチとして扱っていたのを、単位の長さ（1フィート）にそろえた
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
