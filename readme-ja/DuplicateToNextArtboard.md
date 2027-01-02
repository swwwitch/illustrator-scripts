# 選択したオブジェクトを次のアートボードに複製・移動

[![Direct](https://img.shields.io/badge/Direct%20Link-DuplicateToNextArtboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/DuplicateToNextArtboard.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/DuplicateToNextArtboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したオブジェクトを、次のアートボードの同じ位置に複製、または移動します。

### 主な機能

- ［複製］と［移動］をダイアログボックスで選べる（前回の選択を記憶）
- アートボードの左上からの位置を保つ
- 複数のアートボードのオブジェクトを選択しているときは、それぞれの次のアートボードに送る
- 実行後は、複製または移動したオブジェクトが選択された状態になる。続けて実行すると、さらに次のアートボードに進む

### 使い方

1. オブジェクトを選択する
2. スクリプトを実行し、［複製］か［移動］を選ぶ
3. ［OK］をクリックする

### 注意点

- 「次」は、［アートボード］パネルの並び順です
- 最後のアートボードにあるオブジェクトは、そのまま残ります（最初のアートボードには戻りません）
- アートボードの外にあるオブジェクトは、現在のアートボードにあるものとして扱います
- 複製したオブジェクトは、元と同じレイヤーの、元のすぐ前面に入ります

### 更新履歴

- v1.0.0（2027-01-02）初期バージョン
