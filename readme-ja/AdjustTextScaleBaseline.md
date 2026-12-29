# フォントサイズやベースラインの調整

[![Direct](https://img.shields.io/badge/Direct%20Link-AdjustTextScaleBaseline.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AdjustTextScaleBaseline.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AdjustTextScaleBaseline.md)
)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要：

- Illustrator上で選択文字のフォントサイズ、拡大率、ベースラインシフト、カーニング、トラッキングを調整
- ダイアログボックスで数値入力し、即時プレビューと適用が可能

<img alt="" src="https://www.dtp-transit.jp/images/ss-806-638-72-20250724-075951.png" width="70%" />

### 主な機能：

- 見かけのサイズとフォントサイズの変換
- 水平・垂直比率を個別調整可能
- ベースラインシフト、カーニング、トラッキングの指定
- OKで確定、リセットで初期状態に復元

### 更新履歴：

- v1.0 (20250723) : 初期バージョン
- v1.1 (20250724) : ベースラインシフトとカーニング対応
- v1.2 (20250723) : プレビュー反映の強化、100%時の見かけディム処理、shiftキー刻み修正
- v1.3 (20250724) : トラッキング機能追加、UI微調整
- v1.5.0 (20260927) : 数値欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（次の整数へ、shift＋で次の10の倍数へ）
- v1.5.1 (20260928) : ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v1.5.2 (20260929) : ダイアログの不透明度を98%に変更
- v1.5.3 (20260930) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.5.4 (20260930) : 初めて開くときにダイアログを右へずらす独自の配置をやめた
- v1.5.5（2026-10-01）ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた

### 更新履歴

- v1.5.11（2026-12-30）Esc で閉じると、プレビューの変更が適用されたままになる問題を修正
- v1.5.10（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.5.9（2026-12-09）∧∨ボタンの描き直しを、ダイアログボックスが表示される前は省くようにした（開くのが遅くなる原因になっていた。共通部品の更新）
- v1.5.8（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.5.7（2026-11-22）ウインドウのタイトルからバージョンを外し、左下にスクリプト名とバージョンを表示（クリックで［このスクリプトについて］）
- v1.5.6（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
