# 選択したオブジェクトを1つずつ個別にグループ化

[![Direct](https://img.shields.io/badge/Direct%20Link-GroupEachSelection.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/group/single-function/GroupEachSelection.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/GroupEachSelection.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択したオブジェクトを、1 つずつ個別のグループにまとめます。
- まとめて 1 つのグループにするのではなく、オブジェクトの数だけグループができます。

### 使い方

1. 対象のオブジェクトを選択する
2. スクリプトを実行する

### 注意点

- 新しいグループは元のオブジェクトと同じ親階層に作られ、重なり順も維持されます。
- ドキュメントが開かれていない場合、選択がない場合はアラートを表示して終了します。

### 更新履歴

- v1.0.5（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.2 (20260927) : 処理後に作成したグループを選択するように変更。英語環境ではアラートを英語で表示。文字ツールで文字を選択しているときはアラートを表示して終了するよう修正
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.4（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
