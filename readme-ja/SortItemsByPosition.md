# 座標を基準に重ね順を変更

[![Direct](https://img.shields.io/badge/Direct%20Link-SortItemsByPosition.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/sort/SortItemsByPosition.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SortItemsByPosition.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- ページアイテムをX座標またはY座標で並べ替え、重ね順を更新します。

![](https://www.dtp-transit.jp/images/ss-696-588-72-20250706-210814.png)

### 主な機能

- X/Y座標による昇順ソート
- 反転ボタンで順序の切り替え
- ランダムボタンでランダム化
- 選択オブジェクトまたはアートボード内オブジェクト限定選択
- レイヤーを移動し、空レイヤーを削除するオプション

### 処理の流れ

1. 対象オブジェクトを収集
2. 並べ替え基準を選択
3. プレビューを確認
4. OKで確定

### 更新履歴

- v1.0.11（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0 (20250706) : 初期バージョン
- v1.0.1 (20250707) : ランダム機能を追加
- v1.0.3 (20260928) : ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v1.0.4 (20260929) : ダイアログの不透明度を98%に変更
- v1.0.5 (20260930) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.0.6（2026-10-01）ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.0.7（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.8（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.9（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.0.10（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）

