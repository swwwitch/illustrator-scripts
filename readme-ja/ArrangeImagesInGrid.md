# 選択した配置画像をグリッド状に並べる

[![Direct](https://img.shields.io/badge/Direct%20Link-ArrangeImagesInGrid.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/ArrangeImagesInGrid.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ArrangeImagesInGrid.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択した配置画像を、列数と間隔を指定してグリッド状に並べ直します。並べる順番と画像の大きさも、プレビューを見ながら指定できます。

### 主な機能

- ［列数］を指定すると、画像の数から行数が決まる
- 左右と上下の間隔を指定できる（リンクアイコンで同じ値にそろえる）
- 並び順は［位置（左上から）］［重ね順（前面から）］［ファイル名］から選べる。ファイル名の数字は、数の大きさで比べる
- 大きさは［そのまま］［幅をそろえる］［高さをそろえる］［枠に収める］から選べる。縦横比は保つ
- セルより小さい画像をどこに寄せるかを、9点から選べる
- ［セルの大きさをそろえる］をオンにすると、すべてのセルを一番大きい画像に合わせる

### 使い方

1. 並べる配置画像を選択する
2. スクリプトを実行し、列数、間隔、並び順などを指定する
3. プレビューを確認して［OK］をクリックする。［キャンセル］で元の配置に戻る

### 注意点

- 対象は、リンク画像、埋め込み画像、画像を含むグループです。それ以外のオブジェクトは動きません
- クリップグループは、マスクの大きさで計算します
- 選択した画像全体の左上を基準に並べます
- 大きさを変えると、線や効果も一緒に拡大・縮小されます
- 設定は、列数、幅、高さを除いて Illustrator を終了するまで残ります

### 更新履歴

- v1.0.2（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.1（2026-12-09）∧∨ボタンの描き直しを、ダイアログボックスが表示される前は省くようにした（開くのが遅くなる原因になっていた。共通部品の更新）
- v1.0.0（2026-11-21）初期バージョン
