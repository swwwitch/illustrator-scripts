# 文字属性・段落属性を取得して保存

[![Direct](https://img.shields.io/badge/Direct%20Link-CopyTextAttributesToClipboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/CopyTextAttributesToClipboard.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/CopyTextAttributesToClipboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択したテキストの先頭文字を基準に、文字属性・段落属性を取得して保存します。

保存先は永続エンジン "FontClipboard" の `$.global.FontClipboard` で、ApplyTextAttributesFromClipboard.jsx から読み取って適用できます。

### 主な機能

- フォント（PostScript名・ファミリ名・スタイル）／フォントサイズ／行送り／自動行送り
- 文字ツメ／トラッキング／自動カーニング（種別と表示名）／プロポーショナルメトリクス
- 組み方向（値と表示名）／行揃え（値と表示名）

### 使い方

1. コピー元のテキストを選択します（文字ツールで部分選択しても構いません）。
2. スクリプトを実行します。
3. ApplyTextAttributesFromClipboard.jsx で適用します。

### 注意点

- 取得の基準になるのは、選択範囲の先頭文字です。
- 保存内容は `#targetengine "FontClipboard"` に置かれるため、Illustratorを終了すると失われます。

### 更新履歴

- v1.3.14（2027-01-02）ダイアログボックスの左下にスクリプト名・バージョン、右下に「DTP Transit」を表示するようにした
- v1.3.13（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.3.0 (2026-05-21)
- v1.3.2 (2026-09-28) : ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v1.3.3 (2026-09-28) : 一時アクションの読み込み・実行・解除を共通の処理にし、失敗してもアクションセットと一時ファイルが残らないようにした。ボタン行を共通の部品で組むようにした
- v1.3.4 (2026-09-29) : ダイアログの不透明度を98%に変更
- v1.3.5 (2026-09-30) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.3.6 (2026-09-30) : 右側のボタンだけのボタン行を左右中央に並べるようにした
- v1.3.7（2026-10-01）右側のボタンだけの行は、ダイアログの内側の幅（左右の余白を除く）が 200px 以内なら中央、それより広ければ右揃えに変更
- v1.3.8（2026-10-01）ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.3.9（2026-10-01）ボタン行の下に余白を加え、Illustrator 標準のダイアログに合わせた
- v1.3.10（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.3.11（2026-10-16）右のボタンだけのボタン行を左右中央に置く幅を、ダイアログの内側の幅 240px 以内に広げた（200px から変更、共通部品の更新）
- v1.3.12（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
