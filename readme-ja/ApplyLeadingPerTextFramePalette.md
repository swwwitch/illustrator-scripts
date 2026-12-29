# 行頭の文字サイズを基準に行送りを再計算

[![Direct](https://img.shields.io/badge/Direct%20Link-ApplyLeadingPerTextFramePalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/ApplyLeadingPerTextFramePalette.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ApplyLeadingPerTextFramePalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択された各テキストフレームの各行について、行頭数文字のフォントサイズを基準に行送りを再計算して適用します。

適用する行送りの割合はダイアログで指定できます。

### 使い方

1. 対象のテキストフレームを選択します。
2. スクリプトを実行します。
3. 行送りの割合を指定して実行します。

### 注意点

- テキストの一部（TextRange）を選択している場合は、その親のテキストフレームに正規化して処理します。
- 行送りの値そのものではなく、自動行送りの値（％）を変更して調整します。
- 割合を固定した派生版として ApplyLeadingPerTextFrame110.jsx / 150.jsx / AUTO.jsx があります。

### 更新履歴

- v1.2.11（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.2.10（2026-12-15）適用できなかったとき（ドキュメントや選択が無い・途中で失敗した）に知らせるようにした。∧∨の連打で最後の値が適用されないことがある不具合と、何も選ばずに開くと110%なのに量の欄が175になる不具合を修正
- v1.2.9（2026-12-15）行送り・段落前のアキ・段落後のアキ・行送りの種類のどれかを変えると、ほかの項目もパレットの値で上書きされていた不具合を修正（変えた項目だけを適用）
- v1.2.8（2026-12-09）∧∨ボタンの描き直しを、ダイアログボックスが表示される前は省くようにした（開くのが遅くなる原因になっていた。共通部品の更新）
- v1.2.7（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.2.6（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.2.5（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.2.4（2026-10-10）Illustrator を複数バージョン同時に起動していると、別のバージョンを操作してしまう不具合を修正
- v1.2.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.2.2（2026-10-03）常駐エンジンを共通エンジン `SwwwitchPalettes` に変更し、［常駐パレットをまとめて閉じる］で閉じられるようにした
- v1.2.1（2026-10-01）ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.2.0（2026-09-27）数値欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（次の整数へ、shift＋で次の10の倍数へ）。
- v1.1.2（2026-09-26）ファイル名を `ApplyLeadingPerTextFrame.jsx` から `ApplyLeadingPerTextFramePalette.jsx` に変更。
- v1.1.0 (2026-07-08)
