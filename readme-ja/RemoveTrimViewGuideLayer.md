# 「Guides Preview for Trim View」レイヤーを削除

[![Direct](https://img.shields.io/badge/Direct%20Link-RemoveTrimViewGuideLayer.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/RemoveTrimViewGuideLayer.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/RemoveTrimViewGuideLayer.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

「Guides Preview for Trim View」レイヤーを探し、ロックと非表示を解除してから削除し、結果をアラートで報告します。

### 使い方

1. 対象のドキュメントを開きます。
2. スクリプトを実行します。

### 注意点

- トリミング表示が残したプレビュー用レイヤーを取り除くための簡易ツールです。
- レイヤー名の先頭にある `*` と前後の空白は無視して照合します。
- 対象が見つからない場合や削除に失敗した場合も、その旨をアラートで報告します。

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0
- v1.0.1 (2026-09-27): 「ドキュメントがありません」を「ドキュメントが開かれていません。」に統一し、英語環境ではメッセージを英語で表示
- v1.0.2（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
