# アクティブなアートボードをPNG24で書き出し

[![Direct](https://img.shields.io/badge/Direct%20Link-export200.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/export200.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/export200.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- アクティブなアートボードを PNG24 形式で書き出します。
- 解像度 200%、アートボードでクリップ、アンチエイリアスあり
- 背景は白に固定（透過なし）
- 保存先はドキュメントと同じフォルダー、ファイル名は「ドキュメント名.png」
- 書き出し中は「Guides Preview for Trim View」レイヤーを一時的に非表示にし、完了後に再表示
- 書き出し後、Mac では保存フォルダーを Finder で開きます

### 使い方

1. 書き出したいアートボードをアクティブにする
2. スクリプトを実行する

### 更新履歴

- v1.1.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.1.2（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.1.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.1.0 (2026-10-01) フォルダーを開くとき、補助アプリ OpenInFileViewer.app があれば Path Finder の起動中は Path Finder で開くようにした
- v1.0.1 (2026-09-27) 未保存のドキュメントでは警告して中止するよう変更。元から非表示の「Guides Preview for Trim View」レイヤーを書き出し後に表示してしまう不具合を修正。警告を日英の切り替えに対応
