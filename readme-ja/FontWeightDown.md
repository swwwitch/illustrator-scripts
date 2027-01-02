# 選択テキストのフォントを一つ下のウェイトに切り替え

[![Direct](https://img.shields.io/badge/Direct%20Link-FontWeightDown.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/FontWeightDown.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/FontWeightDown.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

選択しているテキストのフォントを、同じファミリーの一つ細いウェイトに切り替えます。一つ太くするときは [FontWeightUp](FontWeightUp.md)、見本を見比べて選ぶときは [FontWeightPicker](FontWeightPicker.md) を使います。

### 主な機能

- 同じファミリー・同じ系列（イタリック、Condensed などの字幅）の中で、一つ細いスタイルに切り替える
- 異なるフォントが混在していても、それぞれ一段ずつ下げる
- グループの中のテキストや、文字ツールで選択した一部の文字にも対応
- ウェイトの判定は [TypefaceSampler](TypefaceSampler.md) と同じ

### 使い方

1. テキストまたはグループを選択する（文字ツールで一部の文字を選択してもよい）
2. スクリプトを実行する（ダイアログボックスは出ません）

### 注意点

- 合成フォントと、ファミリーの中で最も細いウェイトは変更しません。変更しなかったフォントは最後に一覧で表示します
- 別々のファミリーとして並ぶフォントは、スクリプト冒頭の `FAMILY_GROUPS` に細い順で登録すると、一つのファミリーとして扱います（sw-L / sw-R / sw-B / sw-H は登録済み）
- 1文字ずつ書き換えるため、長い文章では時間がかかることがあります

### 紹介記事

- [DTP Transit 別館｜note](https://note.com/dtp_tranist/n/n255437cfdba0)

### 更新履歴

- v1.0.4（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0.3（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.2（2026-11-08）ウェイトの判定を TypefaceSampler v1.4.13 にそろえた
- v1.0.1（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.0（2026-09-28）初期バージョン
