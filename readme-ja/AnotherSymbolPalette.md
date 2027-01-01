# シンボルを見本から選んで配置するパレット

[![Direct](https://img.shields.io/badge/Direct%20Link-AnotherSymbolPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/symbol/AnotherSymbolPalette.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AnotherSymbolPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

ドキュメントのシンボルを見本で一覧表示する常駐パレットです。見本をクリックすると、現在のアートボードの中央にシンボルを1つ配置します。

### 主な機能

- 作業中のドキュメントのシンボルを、見本で一覧表示（多いときはスクロール）
- 見本をクリックして、シンボルを1つ配置。配置したシンボルは選択した状態になる
- 見本の背景を、白、グレー、黒から選択

### 使い方

1. シンボルのあるドキュメントを開いて、スクリプトを実行します。
2. 見本をクリックします。現在のアートボードの中央に、シンボルがもとの大きさで配置されます。
3. ドキュメントを切り替えたときや、シンボルを追加・変更したときは、［更新］をクリックします。

### オプション

- 背景：見本の背景の色です。白いシンボルを確かめるときに使います。配置するシンボルには影響しません
- 更新：作業中のドキュメントのシンボルを読み込み直します

### 注意点

- シンボルは、選択中のレイヤーに配置します。レイヤーがロックまたは非表示のときは配置しません。
- 見本にポインターを合わせると、シンボルの名前を表示します。
- 見本を作るときに、作業用のドキュメントを一瞬開き、保存せずに閉じます。作業中のドキュメントにも一時レイヤーを作って消すので、取り消しの履歴に残ることがあります。
- 見本を作るのは300個までです。超えた分は、見本が空白になります。
- まれに、Illustrator が名前を返さないシンボルがあり、そのシンボルは一覧に出ません。ドキュメントを開き直すと出るようになります。
- パレットの位置と背景の色は、Illustrator を終了するまで覚えています。
- パレットは esc キーでも閉じられます。
- Illustrator 2027 で動作を確認しています。

### 更新履歴

- v1.0.0（2027-01-01）初版
