# 選択したオブジェクトを幅や高さ、不透明度、カラーでソート

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartObjectSorter.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/sort/SmartObjectSorter.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SmartObjectSorter.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

![ss-1854-1192-72-20250602-073752](https://github.com/user-attachments/assets/a7e71b0b-6720-4747-a141-511226d1896f)


- 並び方向：「横並び」または「縦並び」
    
    選択オブジェクトの配置に応じて自動判定され、初期選択に反映される
    
- 並び順：「小さい順」「大きい順」「ランダム」
    
    対象属性（高さ・幅など）を元に昇順／降順に並べる
    
- 配置間隔：「均等に再配置する」または「元の間隔を保持する」
    
    配置の密度を調整するためのオプション
    
- 整列方向：選択した基準に応じて「左」「右」「上」「下」を指定可能
    
    使用できない整列方向は自動的に無効化される


![](https://www.dtp-transit.jp/images/ss-1038-924-72-20250713-081248.png)


### 更新履歴

- v0.0.1 (20240603) : 初版
- v0.0.2 (20240604) : 整列機能を調整
- v0.0.3 (20240604) : 天地中央の整列を修正、自動プレビューを無効化
- v0.0.4 (20240604) : 幅・高さの統一機能を追加、UI改善
- v0.1.0 (20260927) : 数値欄にステップボタン（∧∨）を追加。↑↓キーもステップボタンと同じ処理で増減するように変更（次の整数へ、shift＋で次の10の倍数へ）
- v0.1.1 (20260928) : ダイアログを前回閉じた位置で開き、選択中のオブジェクトに重なるときは左右にずらすようにした。不透明度を97%にそろえた
- v0.1.2 (20260928) : ボタン行を共通の部品で組むようにした
- v0.1.3 (20260929) : ダイアログの不透明度を98%に変更
- v0.1.4 (20260930) : 文字ツールで文字を選択して実行するとエラーになる不具合を修正
- v0.1.5（2026-10-01）ダイアログの手書きの中央配置をやめ、位置を共通部品に一本化。ウィンドウ・パネルの余白と間隔を共通部品（UIレイアウト）にそろえた
- v0.1.6（2026-10-01）ボタン行の下に余白を加え、Illustrator 標準のダイアログに合わせた
- v0.1.7（2026-10-04）項目名のコロンを「 :」（半角スペース＋半角コロン）に変更（共通部品の更新）
- v0.1.8（2026-12-02）先頭の SCRIPTMETA を削って再配布しても、バージョン・README などのリンク・設定の保存名がそのまま使えるようにした（共通部品の更新）
- v0.1.9（2026-12-07）［プレビュー境界］をオンにしても、揃えが常にオブジェクトの境界で行われていた不具合を修正
- v0.1.10（2026-12-09）∧∨ボタンの描き直しを、ダイアログボックスが表示される前は省くようにした（開くのが遅くなる原因になっていた。共通部品の更新）

### note

- [【Illustrator】選択したオブジェクトを幅や高さ、不透明度、カラーでソートするスクリプト｜DTP Transit 別館](https://note.com/dtp_tranist/n/n663264db75ff)