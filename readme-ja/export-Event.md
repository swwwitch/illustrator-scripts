# 全アートボードを名前ごとのルールでPNG書き出し

[![Direct](https://img.shields.io/badge/Direct%20Link-export--Event.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/export-Event.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/export-Event.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

  すべてのアートボードを、名前ごとのルールで PNG 書き出しします。ダイアログボックスは開かず、すぐに実行します。
  書き出しが終わったら、保存先のフォルダを開きます（macOS のみ）。

### 設定

  スクリプトの「ユーザー設定」で変更できます。

  - `SHOW_DIALOG`（初期値 `false`） … `true` にすると、書き出すアートボードを選ぶダイアログボックスを開く。一覧に倍率と背景（透明・白）を表示し、初期状態はすべて選択
  - `CLOSE_AFTER_EXPORT`（初期値 `false`） … `true` にすると、書き出し後にドキュメントを閉じる。未保存の編集がある場合は保存を確認する
  - `REVEAL_FOLDER`（初期値 `true`） … 書き出し後に保存先を開く（macOS のみ）

  `CLOSE_AFTER_EXPORT` と `REVEAL_FOLDER` は、ダイアログボックスを開くときはチェックボックスの初期値になります。

### 書き出しルール

  - "title" / "title2" / "op"（"-..." 付きを含む） … 背景「透明」で 100% 書き出し
  - "シンボル一覧" … 書き出し対象外
  - 上記以外 … 背景「白」で 100% 書き出し

  ルールを追加・変更する場合は `buildExportJobs()` を編集してください。
  空配列を返せば「除外」、複数要素を返せば「複数倍率の書き出し」になります。

### 出力

  - 保存先 … ドキュメントと同じフォルダ
  - ファイル名 … "<ドキュメント名>-<アートボード名>[suffix].png"
  - 書き出し後は macOS のみ保存先を開く（`REVEAL_FOLDER` で切り替え）

### Path Finder で開く

  補助アプリ `/Applications/OpenInFileViewer.app` があると、Path Finder が起動しているときは Path Finder で、起動していなければ Finder で保存先を開きます。補助アプリが無い場合は Finder で開きます。

  補助アプリはリポジトリの [helpers/OpenInFileViewer.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/OpenInFileViewer.applescript) から作ります。

  ```
  osacompile -o /Applications/OpenInFileViewer.app helpers/OpenInFileViewer.applescript
  ```

### 更新履歴
- v1.3.0（2026-12-21）ダイアログボックスを開かずに、すべてのアートボードを書き出すようにした（`SHOW_DIALOG` で表示に戻せる）。"op" の背景を透明に変更。書き出し後にドキュメントを閉じる動作を初期OFFに変更。保存先は、PNG の書き込みとドキュメントを閉じる処理が終わってから開くようにした
- v1.2.5（2026-12-14）"Doorkeeper" の 200% 書き出しをやめ、100% だけにした
- v1.2.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.2.3（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.2.2（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.2.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）


#### v1.2.0（2026-10-01）

- 一覧の下に［書き出し後にドキュメントを閉じる］［書き出し後に保存先を開く］を追加（どちらも初期ON、保存先を開くのは macOS のみ）。補助アプリがあれば Path Finder の起動中は Path Finder で開く

#### v1.1.2（2026-10-01）

- ボタン行の下に余白を加え、Illustrator 標準のダイアログに合わせた

#### v1.1.1（2026-10-01）

- 進捗パレットのキャンセルボタンを共通のボタン行部品で作るようにした
- ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた

  - 2025-04-22 … 初版
  - 2026-06-03 … 書き出し前に "Guides Preview for Trim View" レイヤー（"*" 付き含む）を非表示にし、書き出し後に再表示 / 未保存ドキュメントのガードを追加
  - 2026-06-15 … "Guides Preview for Trim View" レイヤー（"*" 付き含む）を非表示ではなく書き出し前に削除するよう変更
  - 2026-06-17 … 定数の巻き上げで削除が機能していなかった不具合を修正。仕様を再び「書き出し前に非表示 → 書き出し後に再表示」に戻す（中断・エラー時も再表示）
  - 2026-07-03 … 進捗ウィンドウを native progressbar に戻す / "Guides Preview for Trim View" レイヤーの非表示・再表示処理を削除
  - 2026-09-27 … v1.0.5 警告・進捗表示を日英の切り替えに対応（英語環境では英語のみ表示）
  - 2026-09-30 … v1.1.0 書き出すアートボードをダイアログで選べるようにした（一覧に倍率と背景を表示）

### スクリプト情報

- バージョン: v1.3.0
