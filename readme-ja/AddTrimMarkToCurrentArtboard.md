# 現在のアートボードに日本式トンボを作成

[![Direct](https://img.shields.io/badge/Direct%20Link-AddTrimMarkToCurrentArtboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/single-function/AddTrimMarkToCurrentArtboard.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AddTrimMarkToCurrentArtboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 常に現在のアートボードに対して、日本式トンボを作成するIllustrator用スクリプトです。
- 専用の「トンボ」レイヤーを最初に取得または作成し、その上にアートボード矩形を1つだけ作成します。
- その矩形を元にトリムマークを作成し、同じオブジェクトをそのままガイド化します。
- 「トンボ」レイヤーがロックされている場合はいったん解除して処理し、終了時に元のロック状態へ戻します。

### 主な機能

- 常に現在のアートボードを対象にトリムマークを作成
- 「トンボ」レイヤーを自動取得／未存在時は新規作成
- アートボード矩形1つのみを使用（複製なし）
- 同一オブジェクトでトンボ生成とガイド化を完結
- 「トンボ」レイヤーの元のロック状態を維持

### 処理の流れ

1. 「トンボ」レイヤーを取得し、なければ新規作成
2. 環境設定で日本式トンボをONに設定
3. 「トンボ」レイヤー上にアートボード矩形を1つ作成
4. その矩形を元にトリムマーク作成メニューを実行
5. 同じ矩形オブジェクトをガイド化
6. finally で選択解除を行い、「トンボ」レイヤーのロック状態を元に戻す

### 紹介記事

- [【Illustrator】現在のアートボードにトンボを作成する｜DTP Transit 別館](https://note.com/dtp_tranist/n/n40e3e39cf9f2)

### 更新履歴

- v1.1.3（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.0 (20250205) : 初期バージョン
- v1.1 (20260401) : 「トンボ」レイヤーがロックされている場合はいったん解除して処理し、終了時に元のロック状態へ戻すように変更
- v1.1.1 (20260927) : ドキュメントが開かれていないときは何もしないように修正
- v1.1.2 (20261202) : 先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）

### スクリプト情報

- バージョン: v1.1.1
