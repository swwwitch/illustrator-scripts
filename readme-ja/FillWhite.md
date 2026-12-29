# 塗りを白、線をなしにする

[![Direct](https://img.shields.io/badge/Direct%20Link-FillWhite.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/FillWhite.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FillWhite.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したオブジェクトのアピアランスを消去してから、線をなし、塗りを白、不透明度を100%にします。

### 主な機能

- アピアランスを消去して、効果や追加した塗り・線を取り除く
- 線をなし、塗りを白（CMYK は K0、RGB は R255 G255 B255）、不透明度を100%にする
- ドキュメントの既定の塗りと線も同じ設定にそろえる（このあと描くオブジェクトにも適用される）

### 使い方

1. オブジェクトを選択します。
2. スクリプトを実行します。

### 注意点

- アピアランスを消去するため、効果・追加した塗りや線・グラフィックスタイルは失われます。
- グループやテキストオブジェクトには塗りを設定しません（不透明度だけ100%にします）。

### 更新履歴

- v1.0.2（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.1 (2026-12-02) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.0 (2026-10-31) : 初版
