# スウォッチの連続適用

[![Direct](https://img.shields.io/badge/Direct%20Link-AutoApplySwatches.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/AutoApplySwatches.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AutoApplySwatches.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

UIはありません。

選択中のオブジェクトに対して、スウォッチパネルで選択されているスウォッチを順に適用します。

- テキストが1つの場合には、文字単位で変更
- テキストが2つの場合には、テキストオブジェクトごとに変更
- パスやテキストは塗りのみなら塗り、線のみなら線、塗りと線があれば塗りと線に別の色を付ける（線幅0は1ptに）

## 概要：

スウォッチパネルで選択されているスウォッチ、または全スウォッチの中からプロセスカラーを使い、
選択オブジェクトやテキストに順またはランダムでカラーを適用します。

## 処理の流れ：

1. ドキュメントと選択状態の確認
2. スウォッチの取得（未選択時はプロセスカラーからランダム取得）
3. テキスト1つ選択時は文字ごとにスウォッチを適用
4. 複数オブジェクト選択時は位置順に並べ替えてスウォッチを適用

## 対象：

TextFrame, PathItem, CompoundPathItem（内部のPathItem含む）

ロックされたオブジェクトと非表示のオブジェクトは、グループ内にあっても対象にしません。

## 限定条件：

オブジェクトが選択されていること

## 謝辞：

sort_by_position.jsx（shspage氏）を参考にしました。
https://gist.github.com/shspage/02c6d8654cf6b3798b6c0b69d976a891

## 更新履歴

- v1.2.4（2027-01-02）ロックされたオブジェクトと非表示のオブジェクトを、グループ内にあっても対象にしないように変更
- v1.2.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0（2024-11-03）初期バージョン
- v1.0.1（2025-06-25）スウォッチを選択していないときには、全スウォッチを対象に
- v1.0.2（2026-09-27）エラーメッセージのコロンを全角に
- v1.0.3（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.1.0（2026-10-20）線のみを選択しているときは線にカラーを適用（線幅0は1ptに）
- v1.2.1（2026-10-21）オブジェクトやテキストごとに、塗りのみは塗り、線のみは線、塗りと線は両方に別のカラーを適用
- v1.2.2（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）



