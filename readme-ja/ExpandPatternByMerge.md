# パターンなどの塗りを［合流］で通常のパスにまとめる

[![Direct](https://img.shields.io/badge/Direct%20Link-ExpandPatternByMerge.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/ExpandPatternByMerge.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ExpandPatternByMerge.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択オブジェクトの塗りを［分割・拡張］で展開し、グループ化して［合流］の効果を掛けてからアピアランスを分割します。3D 効果を使わずに、パターンなどの塗りを通常のパスにまとめます。

### 使い方

1. 展開したいオブジェクトを選択します。
2. スクリプトを実行します。

ダイアログボックスは表示されず、そのまま実行されます。

### 処理の流れ

1. ［オブジェクト］＞［分割・拡張］を、塗りだけを対象に実行する
2. 展開した結果をグループ化し、グループ名を「パターンの分割」にする
3. グループに、パスファインダー［合流］の効果を掛ける
4. ［オブジェクト］＞［アピアランスを分割］を実行する

### ExpandPattern との使い分け

[ExpandPattern](ExpandPattern.md) も、パターンの塗りを通常のパスに展開するスクリプトです。途中の方法が異なるので、パターンに合わせて選びます。

- 透明を使ったパターン：ExpandPattern が向いています。このスクリプトでは、重なりの見た目が失われることがあります。
- グラデーションを含むもの：ExpandPattern では、グラデーションが画像になります。画像にしたくないときは、このスクリプトを試してください。

### 注意点

- ［分割・拡張］は、一時的なアクションを読み込んで実行し、終わったら削除します。
- グラデーションが含まれているときは、255 段階に分割します（スクリプト先頭の `EXPAND_GRADIENT_STEPS` で変更できます）。
- 展開すると、パターンの塗りには戻せません。必要に応じて、元のオブジェクトを複製してから実行してください。

### 更新履歴

- v1.0.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.2（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.0（2026-10-04）初版
