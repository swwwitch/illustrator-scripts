# 開いているドキュメントをすべて .ai で保存して閉じる

[![Direct](https://img.shields.io/badge/Direct%20Link-SaveAllAsAIAndClose.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/SaveAllAsAIAndClose.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SaveAllAsAIAndClose.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

開いているすべてのドキュメントを、元のファイルと同じフォルダーに .ai 形式で保存して閉じます。EPS や PDF などを開いて .ai に変えたいときにも使えます。

### 主な機能

- 拡張子だけを .ai に変え、元のファイルと同じ場所に保存する
- 保存できなかったドキュメントは閉じずに残し、最後に一覧で知らせる
- 一度も保存していないドキュメントはスキップし、最後に一覧で知らせる

### 使い方

1. 保存して閉じるドキュメントを開いておく
2. スクリプトを実行する（ダイアログボックスは出ません）

### オプション

保存の設定は、スクリプト冒頭の「ユーザー設定」で変えられます。

| 変数 | 初期値 | 内容 |
|---|---|---|
| `PDF_COMPATIBLE` | `true` | PDF 互換ファイルを作成 |
| `EMBED_LINKED_FILES` | `false` | 配置した画像を含む |
| `EMBED_ICC_PROFILE` | `false` | ICC プロファイルを埋め込む |
| `USE_COMPRESSION` | `true` | 圧縮を使用 |

### 注意点

- 同じ名前の .ai ファイルがあると、確認なしで上書きします

### 更新履歴

- v1.0.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.2（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.0（2026-10-01）初期バージョン
