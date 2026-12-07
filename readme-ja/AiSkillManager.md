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
- 「場所」に今の skills フォルダーの場所を表示（移動済みなら「（シンボリックリンク）」）。途中を省いたときは、ポインターを置くとパス全体が出る

### 使い方

1. スクリプトを実行する
2. 一覧でスキルを選ぶと、バージョンと説明が下に出る
3. ダイアログボックスは Esc キーで閉じる

skills フォルダーを移すとき：

1. ［フォルダーを移動...］（移動済みなら「場所」の右の［変更...］）を押す
2. 移動先のフォルダーを選ぶ（この中に skills フォルダーができる）
3. 移動元と移動先を確かめて［はい］を押す
4. 移し終わると知らせて、ダイアログボックスを閉じる

### 注意点

- skills フォルダーの移動には、補助アプリ `/Applications/AiSkillsFolderMover.app` が要ります。ExtendScript だけではフォルダーの移動もシンボリックリンクの作成もできないためです。[helpers/AiSkillsFolderMover.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/AiSkillsFolderMover.applescript) から次のコマンドで作ります。

```
osacompile -o /Applications/AiSkillsFolderMover.app helpers/AiSkillsFolderMover.applescript
```

- 補助アプリが動かせるのは skills フォルダー（とそのリンク先）だけです。
- 次のときは何も変えません：移動先に skills という名前のものがすでにある／skills フォルダーの中を移動先に選んだ／リンク先のフォルダーが無い
- シンボリックリンクを作れなかったときは、フォルダーを元の場所に戻します。
- AI アシスタントでスキルを編集しているときは、閉じてから移してください。
- ほかの Mac と同じ Dropbox のフォルダーを指すようにすれば、スキルを共有できます。

### 更新履歴

- v1.0.0（2026-12-07）初版
