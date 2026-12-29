# 指定したレイヤーをテンプレート化して接頭辞を付ける

[![Direct](https://img.shields.io/badge/Direct%20Link-SetTemplateLayer.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/SetTemplateLayer.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SetTemplateLayer.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

指定したレイヤーをテンプレート化し、レイヤー名に接頭辞を付けます。

### 使い方

1. 対象のドキュメントを開きます。
2. スクリプトを実行します。
3. 対象のレイヤーを指定して実行します。

### 注意点

- 「指定」を選んだときの対象レイヤー名は `specifiedLayerName`（既定は「下絵」）で決まります。
- レイヤー名に付ける接頭辞は `COMMENT_PREFIX`（既定は `// `）で変更できます。

### 更新履歴

- v1.0.12（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0
- v1.0.2 (2026-09-28): ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v1.0.3 (2026-09-28): ボタン行を共通の部品で組むようにした
- v1.0.4 (2026-09-29): ダイアログの不透明度を98%に変更
- v1.0.5 (2026-09-30): 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.0.6（2026-10-01）常に左右中央だったボタン行を、ダイアログの内側の幅（左右の余白を除く）が 200px 以内なら中央、それより広ければ右揃えに変更。ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.0.7（2026-10-01）ボタン行の下に余白を加え、Illustrator 標準のダイアログに合わせた
- v1.0.8（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.9（2026-10-16）右のボタンだけのボタン行を左右中央に置く幅を、ダイアログの内側の幅 240px 以内に広げた（200px から変更、共通部品の更新）
- v1.0.10（2026-11-22）ウインドウのタイトルからバージョンを外し、左下にスクリプト名とバージョンを表示（クリックで［このスクリプトについて］）
- v1.0.11（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
