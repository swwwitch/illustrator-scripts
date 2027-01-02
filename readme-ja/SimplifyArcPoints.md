# 円弧に置き換えてアンカーポイントを減らす

[![Direct](https://img.shields.io/badge/Direct%20Link-SimplifyArcPoints.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/path/SimplifyArcPoints.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SimplifyArcPoints.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

アンカーポイントの多い曲線を円弧に置き換えて、形をほぼ保ったままアンカーポイントを減らします。トレースしたデータや変換したデータの、円や角丸を整えるのに使えます。

### 主な機能

- 直線の部分は残し、曲線の部分だけを円弧に置き換える
- 直線のない閉じたパスは、アンカーポイントが4つの正円にする
- 処理の前と後のアンカーポイントの数を表示する
- プレビューで形を確認できる
- グループの中のパスと複合パスにも対応

### 使い方

1. パスを選択する
2. スクリプトを実行し、プレビューとアンカーポイントの数を確認する
3. ［OK］をクリックする

### 注意点

- ひと続きの曲線を1つの円弧とみなすので、楕円や自由曲線など、円弧でない曲線は形が変わります
- 直線と曲線の判定は、スクリプト冒頭の `LINE_LENGTH_RATIO` と `SHORT_LINE_RATIO` で調整できます

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（共通部品の更新）
- v1.0.1（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.0（2026-10-17）初期バージョン
