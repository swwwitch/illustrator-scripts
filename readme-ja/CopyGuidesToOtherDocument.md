# ガイドをもう一方のドキュメントへ複製

[![Direct](https://img.shields.io/badge/Direct%20Link-CopyGuidesToOtherDocument.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CopyGuidesToOtherDocument.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CopyGuidesToOtherDocument.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

2つのドキュメントを開いているとき、前面のドキュメントのガイドを、もう一方のドキュメントの同じ位置に複製します。

### 主な機能

- 同じ番号で同じサイズのアートボードどうしを対応させ、アートボード内の同じ位置に複製する
- 元と同じ名前のレイヤーに入れる（なければ作る）
- ロックしたガイドも複製する
- すでに同じガイドがあるときは複製しない
- 複製した本数と、対応しなかったアートボードの数を最後に知らせる

### 使い方

1. 複製元と複製先の2つのドキュメントだけを開く
2. 複製元のドキュメントを前面にして、スクリプトを実行する（ダイアログボックスは出ません）

### 注意点

- 開いているドキュメントがちょうど2つのときだけ実行できます
- 番号またはサイズが一致しないアートボードのガイドは複製しません
- 対象は、中心がアートボードの中にあるガイドです
- 非表示のガイドは複製しません
- 同じガイドも重ねて複製するときは、スクリプト冒頭の `SKIP_DUPLICATES` を `false` にします

### 更新履歴

- v1.0.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.2（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.0（2026-09-07）初期バージョン
