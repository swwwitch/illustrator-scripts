# ライブラリーからグラフィックスタイルを取り込んで適用

[![Direct](https://img.shields.io/badge/Direct%20Link-ImportAndApplyGraphicLibary.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/ImportAndApplyGraphicLibary.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ImportAndApplyGraphicLibary.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

スクリプトと同じ場所に置いた Illustrator ファイル（ライブラリー）のグラフィックスタイルを一覧から選び、選択したオブジェクトに適用します。

### 主な機能

- ライブラリーのグラフィックスタイルを、［スタイル］のメニューに表示する
- ドキュメントにないスタイルは、ライブラリーから自動で取り込む
- ライブラリーのファイルは、自動で開いて閉じる
- 前回選んだスタイルを、Illustrator を終了するまで覚えておく

### 使い方

1. `graphiclibraryzoomin.ai` を、スクリプトと同じフォルダーに置く
2. オブジェクトを選択して、スクリプトを実行する
3. ［スタイル］を選び、［適用］をクリックする

### 注意点

- 取り込むときは、選んだものだけでなく、ライブラリーにあるすべてのスタイルがドキュメントに入ります
- 現在のレイヤーがロックまたは非表示のときは実行できません
- 取り込みにコピーを使うので、クリップボードの中身が変わります
- 別のファイルをライブラリーにするときは、スクリプト冒頭の `GRAPHIC_LIBRARY_NAME` を変えます

### 更新履歴

- v1.0.14（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.13（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.12（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（共通部品の更新）
- v1.0.11（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.10（2026-10-16）右のボタンだけのボタン行を左右中央に置く幅を、ダイアログボックスの内側の幅 240px 以内に広げた（200px から変更、共通部品の更新）
- v1.0.9（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.0（2026-09-20）初期バージョン
