# パスの統計を常駐パレットで表示

[![Direct](https://img.shields.io/badge/Direct%20Link-PathInspectorPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/single-function/PathInspectorPalette.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/PathInspectorPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

- 選択中／全体のパス統計をカウントし、常駐パレットで表示
- 「書き出し」でレポート（テキスト）を書き出し可能
- 常駐パレット化：開いたまま選択を切り替え、［更新］で再集計
- DOM 集計はメインエンジンへ BridgeTalk 委譲（常駐パレットの DOM 切断を回避）

### 主な機能

- パス（オープン／クローズ／アンカー／ハンドル／複合パス／複合シェイプ）を表示
  ※ ガイド（guides=true）はパス統計から除外
- グループ内のパスを再帰的にカウント
- 「書き出し」ボタンで集計結果をテキストファイルとして保存
- ダイアログ位置をセッション中に記憶・復元

### 処理の流れ

- 常駐パレットを表示（多重起動は自動で閉じてから再表示）
- ［更新］押下（または表示直後）にメインエンジンへ集計を委譲
- 戻り値（マーカー方式）を解析し、パス統計パネルを更新
- 書き出しは収集データから生成

---

### スクリプト情報

- バージョン: v1.0.11
- 初回リリース: 20260731
- 最終更新: 2026-10-10

### 更新履歴

- v1.0.11（2026-12-15）ドキュメント全体の集計で、複合パスの中のパスを二重に数えていた不具合を修正。閉じるときの再描画をやめた（Illustrator が落ちることがあった）
- v1.0.10（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v1.0.9（2026-11-20）左下のスクリプト名・バージョンをクリックすると［このスクリプトについて］を表示（スクリプト名のコピー、README などのリンク、Finder に表示。共通部品の更新）
- v1.0.8（2026-11-05）バージョンをタイトルバーから外し、ダイアログボックスの左下に小さく薄く表示（共通部品の追加）
- v1.0.7（2026-10-10）Illustrator を複数バージョン同時に起動していると、別のバージョンを操作してしまう不具合を修正
- v1.0.6（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v1.0.5（2026-10-03）常駐エンジンを共通エンジン `SwwwitchPalettes` に変更し、［常駐パレットをまとめて閉じる］で閉じられるようにした
- v1.0.4（2026-10-01）ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v1.0.3（2026-09-28）キーボードショートカットを共通の部品にした（⌘などを押しているときは反応しない）。
- v1.0.3（2026-09-28）日本語表示で、ステータス行のエラー表示のコロンを全角にそろえた。
- v1.0.2（2026-09-26）ファイル名を `PathInspector.jsx` から `PathInspectorPalette.jsx` に変更。
