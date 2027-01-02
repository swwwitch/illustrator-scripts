# オブジェクトをそれぞれのアートボードの中央に整列

[![Direct](https://img.shields.io/badge/Direct%20Link-CenterAlignToArtboards.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/CenterAlignToArtboards.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CenterAlignToArtboards.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したオブジェクトを、それぞれが載っているアートボードの中央に整列します。複数のアートボードにあるオブジェクトを、まとめて処理できます。

### 主な機能

- ［天地中央］と［左右中央］を個別にオン・オフできる
- オブジェクトごとに、最も広く重なっているアートボードを基準にする（どこにも重なっていなければ、一番近いアートボード）
- テキストは［字形の境界に整列］で整列し、文字の見た目の中央にそろえる
- ［左右中央］では、1行のテキストの行揃えも中央にする
- 実行後に、選択と現在のアートボードを元に戻す

### 使い方

1. 整列するオブジェクトを選択する
2. スクリプトを実行し、［天地中央］［左右中央］を選ぶ
3. ［OK］をクリックする

### 注意点

- 複数のオブジェクトはまとまりとして扱わず、1つずつ中央に移動するので、同じアートボードにあるものは重なります。位置関係を保つときは、先にグループにしてください
- ［左右中央］では、中央揃えのポイント文字に対して、見た目の中央に合わせるカーニングを行頭に設定します
- 文字ツールで文字を選択しているときは、そのテキスト全体が対象です
- チェックの状態は、Illustrator を終了するまで残ります

### 更新履歴

- v1.0.6（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.5（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.4（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（共通部品の更新）
- v1.0.3（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.2（2026-10-16）右のボタンだけのボタン行を左右中央に置く幅を、ダイアログボックスの内側の幅 240px 以内に広げた（200px から変更、共通部品の更新）
- v1.0.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.0（2026-10-03）初期バージョン
