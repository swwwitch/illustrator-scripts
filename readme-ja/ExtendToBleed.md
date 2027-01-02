# アートボードの端にあるオブジェクトを裁ち落としまで伸ばす

[![Direct](https://img.shields.io/badge/Direct%20Link-ExtendToBleed.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/ExtendToBleed.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExtendToBleed.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

アートボードのエッジから指定した距離以内にあるオブジェクトの辺を、裁ち落とし（初期値は3mm）まで伸ばします。エッジの近くにない辺は動きません。

### 主な機能

- アートボードの上下左右を個別に判定し、エッジに近い辺だけを伸ばす（角にあるオブジェクトは2辺）
- エッジの外に少しはみ出していて、裁ち落としに届いていない辺も伸ばす
- グループの中のパス、複合パス、クリップグループのマスクにも対応
- 対象は、選択したオブジェクト、現在のアートボード、すべてのアートボードから選べる
- 伸ばすオブジェクトの数を、実行する前にダイアログボックスで確認できる

### 使い方

1. 必要なら、伸ばすオブジェクトを選択する
2. スクリプトを実行し、対象、［エッジからの距離］、［裁ち落とし］を指定する
3. 件数を確認して［OK］をクリックする

### 注意点

- 拡大ではなく、エッジの近くにあるアンカーポイントを外側へ動かします。円のような曲線は、伸ばした側の形が変わります
- 画像、シンボルなどは伸ばせません。裁ち落としに届いていないものの数を［対象外（画像など）］に表示するので、手作業で調整してください
- テキスト、ガイド、ロックまたは非表示のオブジェクトとレイヤーは対象外です
- 隣のアートボードとの間隔が裁ち落としより狭い側には伸ばしません
- 線幅は考慮せず、パスの位置で判定します

### 更新履歴

- v1.0.0（2027-01-02）初期バージョン
