# オブジェクトを入れ替え

[![Direct](https://img.shields.io/badge/Direct%20Link-SwapNearestItemWithDialogbox.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SwapNearestItemWithDialogbox.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SwapNearestItemWithDialogbox.md)


[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)


---

- 選択中のオブジェクトと、指定方向（上下左右）にある最も近いオブジェクトの位置を入れ替える
- ダイアログボックスを表示中、↑↓キーで上下、←→キーで左右のオブジェクトを入れ替える

### 概要：
選択された1つのオブジェクトを起点に、指定方向（右／左／上／下）にある最も近いオブジェクトと
見た目上の自然な位置で入れ替えるスクリプトです。

### 処理の流れ：
1. ドキュメントと選択状態をチェック
2. 指定方向にある最も近いオブジェクトを検索
3. 高さや幅、隙間を考慮して自然な位置に2つのオブジェクトを入れ替え

### 対象オブジェクト：
PathItem, CompoundPathItem, GroupItem, TextFrame, PlacedItem, RasterItem,
SymbolItem, MeshItem, PluginItem, GraphItem

### 除外オブジェクト：
LegacyTextItem, NonNativeItem, Guide, Annotation, PathPoint、
ロック／非表示のオブジェクトやレイヤー、グループや複合パスの内部構造

### 初版作成日

2025-06-10

更新履歴：
- 1.0.0 初版リリース
- 1.0.1 グループや複合パスの子要素を除外、レイヤーロック対応
- 1.0.2 getCenter() と getSize() の導入によりロジックを整理
- 1.0.3 複数選択時の一時グループ化と解除に対応
- 1.0.4 複数選択時の一時グループ化・解除処理を削除
- 1.0.5 ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた。クリップグループの範囲をマスクで測るようにした（隠れた部分を含めずに探索・入れ替えする）
- 1.0.6 ダイアログの不透明度を98%に変更
- 1.0.7 文字ツールで文字を選択して実行するとエラーになる不具合を修正

### 更新履歴

- v1.0.11（2027-01-02）ダイアログボックスの左下にスクリプト名・バージョン、右下に「DTP Transit」を表示するようにした
- v1.0.10（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.9（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.8（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
