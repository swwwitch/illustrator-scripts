# 「角度の制限」と「キー増加」を変更

[![Direct](https://img.shields.io/badge/Direct%20Link-DirectPrefsPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/DirectPrefsPalette.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/DirectPrefsPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

環境設定の「角度の制限」（Shiftキーを押したときの角度）と「キー増加」（矢印キーの移動量）の変更、
およびガイド・グリッドの表示やロックの切り替えをパレットから行うスクリプトです。詳細はREADMEを参照。

### スクリプト情報

- バージョン: v1.1.6

### 更新履歴

- v1.1.10（2026-12-09）∧∨ボタンの描き直しを、ダイアログボックスが表示される前は省くようにした（開くのが遅くなる原因になっていた。共通部品の更新）
- v1.1.9（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.1.8（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.1.7（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.1.6（2026-10-29）キー入力の増減量のプリセットが定規の単位に合わせて切り替わらなかった不具合を修正（mm は 1・5・10、pt は 1・6・12、px は 0.1・1・8）。定規の単位が歯（H）のとき、単位を「Q」ではなく「H」と表示
- v1.1.5（2026-10-10）Illustrator を複数バージョン同時に起動していると、別のバージョンを操作してしまう不具合を修正
- v1.1.4（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.1.3（2026-10-03）常駐エンジンを共通エンジン `SwwwitchPalettes` に変更し、［常駐パレットをまとめて閉じる］で閉じられるようにした
- v1.1.2（2026-10-01）ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.1.1（2026-09-29）Esc でパレットを閉じるようにした（入力中も効く）
- v1.1.0（2026-09-27）数値欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（次の整数へ、shift＋で次の10の倍数へ）
- v1.0.3（2026-09-26）ファイル名を `DirectPrefs.jsx` から `DirectPrefsPalette.jsx` に変更。
- v1.0.2（2026-09-25）パレットの参照を常駐エンジンに保持し、CloseAllPalettes.jsx から閉じられるようにした。
