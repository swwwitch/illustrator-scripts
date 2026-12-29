# ビデオ定規・境界線などの表示を常駐パレットで切り替える

[![Direct](https://img.shields.io/badge/Direct%20Link-ViewTogglePalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/ViewTogglePalette.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ViewTogglePalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

ビデオ定規・すべてのドキュメントでの定規・ガイド・スマートガイド・アートボード・境界線・カンバスカラー・バウンディングボックスの表示を、ボタン1つで切り替える常駐パレットです。

### 主な機能

| ボタン | 内容 |
| --- | --- |
| ビデオ定規 | ビデオ定規の表示／非表示 |
| すべてのドキュメントで表示 | 環境設定［すべてのドキュメントで定規を表示］（`useGlobalRulers`）のオン／オフ |
| ガイドを表示 | ガイドの表示／非表示 |
| ガイドをロック | ガイドのロック／ロック解除 |
| スマートガイド | スマートガイドのオン／オフ |
| アートボード | アートボードの表示／非表示 |
| 境界線 | エッジの表示／非表示 |
| カンバスカラー | カンバスカラーを「UIに合わせる」と「ホワイト」で切り替え |
| バウンディングボックス | バウンディングボックスの表示／非表示 |

### 使い方

スクリプトを実行するとパレットが開きます。ボタンを押すたびに表示が切り替わります。パレットは `Esc` キー（パレットがアクティブなとき）でも閉じられます。

すでにパレットが開いている状態でもう一度実行すると、新しく開き直さずに既存のパレットを前面に出します。

### 注意点

常駐パレットからは DOM を直接操作できないため、切り替えはすべて BridgeTalk 経由でメインエンジンに委譲しています。

「カンバスカラー」ボタンは `uiCanvasIsWhite` を書き換えたあとに `zoomout` → `zoomin` でキャンバスを描き直し、そのあと元の倍率と表示位置に戻しています。

よく使う環境設定の切り替えは [AiQuickPrefsPalette](AiQuickPrefsPalette.md) が担当します。

### 更新履歴

- v1.0.7（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0（2026-10-03）AiQuickPrefsPalette の表示パネルを別のスクリプトに分けた
- v1.0.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.2（2026-10-10）Illustrator を複数バージョン同時に起動していると、別のバージョンを操作してしまう不具合を修正
- v1.0.3（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.4（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.0.5（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.6（2026-12-15）カンバスカラーを切り替えたあと、ズームの倍率と表示位置を元に戻すようにした（137% などの倍率や最小倍率で戻らなかった）

