# 模式図をクリックしてロックを解除

[![Direct](https://img.shields.io/badge/Direct%20Link-UnlockInSchematic.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/UnlockInSchematic.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/UnlockInSchematic.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 現在のアートボードにあるオブジェクトの模式図を、ダイアログボックスに表示します。
- ロックされているオブジェクトには錠前のアイコンが付きます。クリックすると、そのオブジェクトだけロックを解除できます。

### 主な機能

- ロックされているオブジェクトを、オレンジ色と錠前のアイコンで表示
- クリックでロックを解除、もう一度クリックで元に戻す
- グループの中で個別にロックされているオブジェクトにも対応
- レイヤーのロックにも対応
- 日本語／英語UI

### 使い方

1. 対象のアートボードを選択する
2. スクリプトを実行する
3. 模式図で、ロックを解除したいオブジェクト（または錠前のアイコン）をクリックする
4. ［OK］をクリックする

### 注意点

- ロックの解除は、［OK］をクリックしたときに反映します。［キャンセル］では何も変わりません。
- ロックされているレイヤーにあるオブジェクトをクリックすると、レイヤーのロックも解除します。同じレイヤーのほかのオブジェクトも、個別にロックされていなければ編集できるようになります。
- ロックされているグループの中に、さらにロックされているオブジェクトがあるときは、グループのロックを解除すると錠前のアイコンが表示されます。
- オブジェクトが重なっているときは、錠前のアイコンをクリックすると確実に選べます。
- 非表示のオブジェクト、非表示のレイヤー、ガイド、アートボードの外にあるオブジェクトは表示しません。
- もともとロックされていないオブジェクトは、クリックしても変わりません。

### 更新履歴

- v1.0.0（2026-12-30）初版
