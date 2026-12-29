# AIアシスタントのスキルの一覧と保存場所の変更

[![Direct](https://img.shields.io/badge/Direct%20Link-AiSkillManager.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/AiSkillManager.jsx)

[![English](https://img.shields.io/badge/README-English-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiSkillManager.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### 概要

Illustrator の AI アシスタントに保存したスキルを、ダイアログボックスで一覧にします。スキルを入れている skills フォルダーを Dropbox などへ移し、元の場所にシンボリックリンクを置くこともできます。

スキルは次の場所に、スキルごとのフォルダーとして保存されています。

`~/Library/Preferences/Adobe Illustrator/skills/<スキル名>/SKILL.md`

### 主な機能

- skills フォルダーの中のフォルダー名を、スキルとして名前順に並べる
- 各スキルの SKILL.md の先頭にある version（バージョン）を一覧の列に、選択したスキルの version と description（説明）を下の［選択したスキル］に表示
- SKILL.md が無いフォルダーは、バージョンの列を「—」にし、［選択したスキル］に「（SKILL.md がありません）」と表示
- ［スキルのフォルダーを開く］：skills フォルダー（移動済みならリンク先）を開く。Path Finder が起動していれば Path Finder、そうでなければ Finder
- ［フォルダーを移動...］：skills フォルダーを選んだフォルダーの中へ移し、元の場所にシンボリックリンクを作る
- ［変更...］：移動済みのとき、リンク先の skills フォルダーを別の場所へ移し、シンボリックリンクの向き先を変える
- マージ：移動先（［フォルダーを移動...］［変更...］）にすでに skills フォルダーがあるときは、2つをマージしてそこを指すリンクにする
  - マージ先に無いスキルは写す
  - 同じ名前で中身が異なるスキルは、中のファイルの更新日が新しい方を残す（置き換えたマージ先のスキルはバックアップへ）
  - 今の skills フォルダーは丸ごと、隣の skills-merge-backup-<日時>/source へ移す（何も消さない）
- ［リンクを作成...］：~/Library/Preferences/Adobe Illustrator/skills が無い（リンク切れも含む）とき、Dropbox などにある skills フォルダーを選んで、シンボリックリンクだけを作る（何も移さない）。2台目の Mac で、1台目が Dropbox に置いた skills を使うときに
- 「場所」に今の skills フォルダーの場所を表示（移動済みなら「（シンボリックリンク）」、無いときは「ありません」、リンク切れなら「リンク切れ」）。途中を省いたときは、ポインターを置くとパス全体が出る
- 移動・マージ・リンクのあとは、一覧を読み直して表示し直す

### 使い方

1. スクリプトを実行する
2. 一覧でスキルを選ぶと、バージョンと説明が下に出る
3. ダイアログボックスは Esc キーで閉じる

skills フォルダーを移すとき：

1. ［フォルダーを移動...］（移動済みなら「場所」の右の［変更...］）を押す
2. 移動先を選ぶ。skills という名前のフォルダーを選ぶとそのもの、ほかのフォルダーを選ぶとその中の skills が移動先になる
3. 移動元と移動先を確かめて［はい］を押す（移動先に skills があるときはマージの確認になる）
4. 終わると知らせて、一覧を表示し直す

skills フォルダーが無い Mac で、Dropbox などの skills を使うとき：

1. 「場所」の右の［リンクを作成...］を押す
2. 使う skills フォルダー（またはその親のフォルダー）を選ぶ。無ければ新しく作る
3. 確かめて［はい］を押すと、シンボリックリンクだけを作り、一覧を表示し直す

### 注意点

- skills フォルダーの移動には、補助アプリ `/Applications/AiSkillsFolderMover.app` が要ります。ExtendScript だけではフォルダーの移動もシンボリックリンクの作成もできないためです。[helpers/AiSkillsFolderMover.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/AiSkillsFolderMover.applescript) から次のコマンドで作ります。

```
osacompile -o /Applications/AiSkillsFolderMover.app helpers/AiSkillsFolderMover.applescript
```

  作ったものを zip にした [helpers/AiSkillsFolderMover.app.zip](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/AiSkillsFolderMover.app.zip) もあります。展開して /Applications に置いてください。ダウンロードしたアプリは初回に開けないことがあるので、Finder で右クリック→［開く］を一度行ってください。

- 補助アプリが動かせるのは skills フォルダー（とそのリンク先）だけです。
- 次のときは何も変えません：skills フォルダーの中（または外側）を移動先に選んだ／今の skills フォルダーと同じフォルダーを選んだ／［リンクを作成...］で、skills フォルダーがすでにある
- シンボリックリンクを作れなかったときは、フォルダーを元の場所に戻します。
- AI アシスタントでスキルを編集しているときは、閉じてから移してください。
- ほかの Mac と同じ Dropbox のフォルダーを指すようにすれば、スキルを共有できます。

### 更新履歴

- v1.1.1（2026-12-30）Illustrator 以外のアプリで開いたときに「Illustrator向けのスクリプトです」と知らせて終了するようにした（共通部品の追加）
- v1.1.0（2026-12-07）移動先に skills があるときのマージと、skills が無いとき（リンク切れも含む）の［リンクを作成...］を追加。移動のあと一覧を表示し直すようにした。補助アプリの結果を読めず、移動できたのに「できませんでした」と出ていたのを修正（補助アプリも作り直しが必要）
- v1.0.0（2026-12-07）初版
