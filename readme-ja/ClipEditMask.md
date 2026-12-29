# マスク編集モードへの切り替えとクリッピングマスク作成

[![Direct](https://img.shields.io/badge/Direct%20Link-ClipEditMask.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/ClipEditMask.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/ClipEditMask.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択がクリップグループのときはマスク編集モードへ切り替え、そうでないときは重なり合うオブジェクトごとにクリッピングマスクを作成します。

### 使い方

1. クリップグループ、またはマスクにしたいオブジェクトを選択します。
2. スクリプトを実行します。

### 注意点

- クリップグループでない場合は、重なりを手がかりにオブジェクトをまとめ、グループごとにマスクを作成します。

### 更新履歴

- v1.0.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0
- v1.0.1 (2026-09-30) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.0.2 (2026-12-02) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
