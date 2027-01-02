# 選択オブジェクトをPNG相当でクリップボードにコピー

[![Direct](https://img.shields.io/badge/Direct%20Link-CopyAsPngLikeFigmaWithDialog.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/CopyAsPngLikeFigmaWithDialog.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CopyAsPngLikeFigmaWithDialog.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択オブジェクトを高解像度でラスタライズし、PNG相当のビットマップとしてクリップボードにコピーするIllustrator用スクリプトです。
- 実行時にダイアログで解像度、背景色、アンチエイリアス、余白を設定できます。

### 主な機能

- 解像度（dpi）を選択可能（72〜1200）
- 背景色（透明・白・黒）を指定
- アンチエイリアスON/OFF切替
- 余白の設定
- 日本語／英語インターフェース対応

### 処理の流れ

1. 対象オブジェクトを選択
2. ダイアログで各種設定を指定
3. 一時レイヤーに複製し、ラスタライズと拡大を実行
4. クリップボードにコピー
5. 一時オブジェクトを削除し、選択を復元

### 更新履歴

- v1.1.9（2027-01-02）ダイアログボックスの左下にスクリプト名・バージョン、右下に「DTP Transit」を表示するようにした
- v1.1.8（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0 (20250502) : 初期バージョン
- v1.0.1 (20250603) : ラベル整理と拡大率補正
- v1.1.0 (20260927) : 数値欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（次の整数へ、shift＋で次の10の倍数へ）
- v1.1.1 (20260928) : ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v1.1.2 (20260929) : ダイアログの不透明度を98%に変更
- v1.1.3 (20260930) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.1.4（2026-10-01）ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.1.5（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.1.7（2026-12-09）∧∨ボタンの描き直しを、ダイアログボックスが表示される前は省くようにした（開くのが遅くなる原因になっていた。共通部品の更新）

---
- v1.1.6（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
