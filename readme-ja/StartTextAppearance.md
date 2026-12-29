# テキストのアピアランスを新規塗りから始める

[![Direct](https://img.shields.io/badge/Direct%20Link-StartTextAppearance.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/StartTextAppearance.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/StartTextAppearance.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したオブジェクトのアピアランスを消去し、文字の塗りをなしにしてから新規塗りを追加します。

テキストのアピアランスを組み立てはじめるときの下準備です。

### 主な機能

- アピアランスを消去して、効果や追加した塗り・線を取り除く
- 文字の塗りをなしにする
- アピアランスパネルに新規塗りを追加する（このあとの塗り・線・効果はここから重ねていく）

### 使い方

1. 選択ツールでテキストオブジェクトを選択します。
2. スクリプトを実行します。
3. アピアランスパネルで、追加された塗りに色や効果を設定します。

### 注意点

- アピアランスを消去するため、効果・追加した塗りや線・グラフィックスタイルは失われます。
- 処理は一時的に読み込んだアクションで実行します。実行後、アクションセットは自動で解除されます。

### 更新履歴

- v1.0.2（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.1 (2026-12-02) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.0 (2026-10-31) : 初版
