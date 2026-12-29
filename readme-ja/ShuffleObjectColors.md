# カラーをランダム適用

[![Direct](https://img.shields.io/badge/Direct%20Link-ShuffleObjectColors.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/ShuffleObjectColors.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ShuffleObjectColors.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択オブジェクト（パス／テキスト／複合シェイプ／グループ）に対して、
塗り／線カラーをランダムに再適用します。
除外条件（黒・白）や、カラーの使用比率を保つオプションも搭載。

<img alt="" src="https://www.dtp-transit.jp/images/ss-490-496-72-20250713-081131.png" width="50%" />

### 処理の流れ

1. 対象オブジェクトを収集（グループ・複合パス含む）
2. 指定条件に基づいてカラーを収集
3. カラーをシャッフル
4. 対象オブジェクトに塗り／線を再適用

### 対象

- 選択中の PathItem / TextFrame / GroupItem / CompoundPathItem

### 限定条件

- RGB / CMYK カラーモード対応（内部的に RGB に変換して処理）

### バグ

- CMYK カラーの変換精度に注意（特に黒・白の扱い）
- 白、黒の保持の挙動に注意（除外条件の設定）

### 更新履歴：

- v1.0(2025-06-24) 初版リリース
- v1.2(2025-06-25) ランダム適用・順番適用の切替対応
- v1.1.2(2026-09-28) ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v1.1.3(2026-09-29) ダイアログの不透明度を98%に変更
- v1.1.4(2026-09-30) 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.1.5（2026-10-01）右側に縦に並べていたボタンを下段の標準のボタン行に移した（左に適用、右にキャンセル・OK）。ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.1.6（2026-10-01）ボタン行の下に余白を加え、Illustrator 標準のダイアログに合わせた
- v1.1.8（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）

### 更新履歴

- v1.1.12（2026-12-30）［適用］のあとに Esc で閉じると、色が変わったままになる問題を修正
- v1.1.11（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.1.10（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.1.9（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.1.7（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
