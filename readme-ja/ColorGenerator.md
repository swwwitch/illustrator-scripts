# カラーパレットを生成してスウォッチに登録

[![Direct](https://img.shields.io/badge/Direct%20Link-ColorGenerator.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/ColorGenerator.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ColorGenerator.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

カラーパレットを生成してアートボードに描画し、スウォッチグループにも登録します。

### 主な機能

- 対応アルゴリズム: Tailwind / Lightness / Saturation / Complementary / LCH / すべて
- 生成したパレットをアートボードへ描画
- 同じ内容をスウォッチグループとして登録

### 使い方

1. スクリプトを実行します。
2. アルゴリズムと基準色を指定します。
3. 実行すると、パレットが描画されスウォッチが登録されます。

### 更新履歴

- v1.1.11（2026-12-09）∧∨ボタンの描き直しを、ダイアログボックスが表示される前は省くようにした（開くのが遅くなる原因になっていた。共通部品の更新）
- v1.1.10（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.1.9（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.1.8（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.1.7（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.1.6（2026-10-01）ボタン行の下に余白を加え、Illustrator 標準のダイアログに合わせた
- v1.1.5（2026-10-01）ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.1.4 (20260930) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.1.3 (20260929) : ダイアログの不透明度を98%に変更
- v1.1.2 (20260928) : 英語表示で「HEX:」のコロンの後ろの余分な空白を削除（項目名のコロンを他のスクリプトとそろえた）
- v1.1.2 (20260928) : ボタン行を共通の部品で組むようにした
- v1.1.1 (20260928) : ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v1.1.0 (20260927) : 数値欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（次の整数へ、shift＋で次の10の倍数へ）
- v1.0.1
