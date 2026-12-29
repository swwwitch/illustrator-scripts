# グループから出してレイヤー直下に移動

[![Direct](https://img.shields.io/badge/Direct%20Link-ReleaseFromGroup.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/group/single-function/ReleaseFromGroup.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ReleaseFromGroup.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択中のオブジェクトがグループ内にある場合、親グループをたどって所属レイヤーの直下へ移動します。
- 重ね順の逆転を避けるため、選択オブジェクトは逆順（後ろから）に処理します。

### 使い方

1. グループ内のオブジェクトを選択する
2. スクリプトを実行する

### 紹介記事

- [【Illustrator】既存グループにオブジェクトを合流させたり、特定のオブジェクトを離脱させる｜DTP Transit 別館](https://note.com/dtp_tranist/n/n36fbd4162721)

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3 (20261202) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2 (20260927) : 文字ツールで文字を選択しているときは何もしないように修正
