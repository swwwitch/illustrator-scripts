# 入力したテキストをインストール済みフォントで表示

[![Direct](https://img.shields.io/badge/Direct%20Link-FontSampler.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/FontSampler.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FontSampler.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 入力したテキストを、インストールされているフォントで表示
- 指定したモードに応じて、30個／アートボードいっぱい／すべてのフォントを適用
- アートボードに収まらない場合、「すべて」モードでは新しいアートボードを自動追加

### 主な機能

- ダイアログボックスでテキストを入力
- ラジオボタンで表示モードを選択
- フォントをグリッド状に配置
- 「すべて」モード時にプログレスバー表示

### 更新履歴

- v1.0.12（2027-01-02）ダイアログボックスの左下にスクリプト名・バージョン、右下に「DTP Transit」を表示するようにした
- v1.0.11（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0 (20250806) : 初版リリース
- v1.0.2 (20260928) : ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v1.0.3 (20260929) : ダイアログの不透明度を98%に変更
- v1.0.4 (20260930) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.0.5（2026-10-01）ボタン行を共通部品にそろえ、［キャンセル］［OK］が確実に働くようにした。ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.0.6（2026-10-01）ボタン行の下に余白を加え、Illustrator 標準のダイアログに合わせた
- v1.0.7（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.8（2026-10-16）右のボタンだけのボタン行を左右中央に置く幅を、ダイアログの内側の幅 240px 以内に広げた（200px から変更、共通部品の更新）
- v1.0.9（2026-10-29）入れ子の三項演算子を if/else に書き換え、表示件数（30件・アートボード・すべて）の選択が正しく効くように修正
- v1.0.10（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
