# 選択したグループ内のサブグループを解除して、グループ構造を簡素化

[![Direct](https://img.shields.io/badge/Direct%20Link-SimplifyGroups.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/group/SimplifyGroups.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SimplifyGroups.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択したグループ内のサブグループを再帰的に解除します。
- 最外層のグループと、中にあるクリップグループは解除せず残します（クリップグループの中のサブグループは解除します）。
- グループ以外のオブジェクトも選んでいるときは、それらをグループに取り込みます。グループが複数あるときは、全体をまとめて1つのグループにします。

![](https://www.dtp-transit.jp/images/ss-1464-1026-72-20250707-162428.png)

### 主な機能

- サブグループの再帰的解除
- グループ以外のオブジェクトの取り込み（グループが複数なら自動グループ化）
- Illustratorメニュー「グループ解除」コマンドの利用

### 処理の流れ

1. ドキュメントと選択を確認
2. グループ以外のオブジェクトがあれば、グループが1つならそこへ取り込み、複数ならまとめてグループ化
3. グループ内のサブグループを再帰的に探索し解除

### 注意点

- ロックまたは非表示のサブグループは解除せずに残します。
- 解除したサブグループに付けていた不透明度・描画モード・効果・グラフィックスタイルは失われます。
- グループを複数選んでいるときは、選んだグループもまとめた新しいグループの中で解除されます（クリップグループは残ります）。

### 更新履歴

- v1.3.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.0 (20250707) : 初版公開
- v1.3.1 (20260922) : 処理を整理。テキストでマスクしたクリップグループへの取り込みに対応。ロック・非表示のサブグループは解除せずに残すように変更
- v1.3.2 (20261123) : 中にあるクリップグループを解除せずに残すように変更（マスクが外れないように）
- v1.3.3 (20261202) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
