# クリッピングマスクの作成と解除を切り替える

[![Direct](https://img.shields.io/badge/Direct%20Link-MakeClippingMask.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/MakeClippingMask.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/MakeClippingMask.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択オブジェクトの状態に応じて、クリッピングマスクの作成と解除を切り替えて実行します.

### 主な機能

- クリッピングマスクが設定されていれば、解除してマスクを削除（グループ解除も含む）
- 配置画像やラスター画像には新たにクリッピングマスクを作成
- 配置画像1つとパス1つの選択では、そのパスでマスクを作成
- パスのみを複数選択した場合は、最前面のパスでマスクを作成
- 処理後は作成したクリッピングマスクを選択状態にする

### 使い方

1. 対象のオブジェクトを選択します。
2. スクリプトを実行します。

### 更新履歴

- v1.0.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0 (2025-04-03)
- v1.0.1 (2026-09-30) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v1.0.2 (2026-12-02) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
