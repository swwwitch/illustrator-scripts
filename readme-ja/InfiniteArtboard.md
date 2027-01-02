# アートボードの境目が見えない「無限のカンバス」表示にする

[![Direct](https://img.shields.io/badge/Direct%20Link-InfiniteArtboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/InfiniteArtboard.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/InfiniteArtboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

アートボードやガイドを隠し、カンバスカラーを白にして、どこまでも続く1枚の紙のような表示にします。アートボードを気にせずにアイデアを広げたいときに使えます。

### 主な機能

- トリミング表示、アートボード、ガイド、ビデオ定規をまとめて隠す
- カンバスカラーをホワイトにする
- すでに隠れている項目は、そのままにする

### 使い方

1. 補助アプリを用意する（初回だけ。下の注意点を参照）
2. ドキュメントを開いて、スクリプトを実行する（ダイアログボックスは出ません）

### 注意点

- メニューを切り替えるために、補助アプリ `/Applications/SetAiMenuState.app` を使います。ソースは ai-scripts の `helpers/SetAiMenuState.applescript` で、`osacompile -o /Applications/SetAiMenuState.app helpers/SetAiMenuState.applescript` で作ります
- 補助アプリには［システム設定］→［プライバシーとセキュリティ］→［アクセシビリティ］の許可が要ります
- 補助アプリがないときは、カンバスカラーだけを変えます
- メニューはスクリプトの終了直後に切り替わります
- 元の表示に戻す機能はありません。［表示］メニューか [ViewToggles](ViewToggles.md) で戻してください
- 英語版のメニュー名は未検証です
- macOS 専用です

### 更新履歴

- v1.0.2（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.1（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.0（2026-10-09）初期バージョン
