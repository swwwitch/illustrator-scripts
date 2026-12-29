# Filter scripts by keyword and run them

[![Direct](https://img.shields.io/badge/Direct%20Link-AiScriptLauncher.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/AiScriptLauncher.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiScriptLauncher.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Once your script collection grows, just finding the one you want takes time. This launcher filters the `.jsx` / `.js` / `.jsxbin` files in a chosen folder by keyword and runs the selected script on the spot.

Folders and file names are shown in two side-by-side lists, so you reach the script you want without walking the hierarchy. Each file name comes with the script's description, which helps tell apart scripts whose names alone are unclear.

### Features

- Incremental search that narrows the candidates as you type
- Two lists: folders on the left, file names on the right. Picking a folder fills the right list with its contents
- The column next to each file name shows the script's description (`SCRIPT_DESCRIPTION_JA`), and the keyword search covers it too. Drag the header divider to resize the columns
- AND search with space-separated terms
- A clear (×) button next to the keyword field empties it in one click, and is dimmed while the field is empty
- Words that appear often in the filtered results become one-click buttons, so you can drill down step by step
- Option double-click reveals a script in the Finder; double-clicking a folder opens it
- Nested subfolders (such as `artboard/backup`) can be excluded in one click
- The target folder and keyword settings are remembered, so they survive a restart

### Usage

1. Choose your script folder on the first run. Later runs reopen the remembered folder
2. Type in the keyword field to narrow the candidates
3. Pick a folder in the left list to list only that folder's file names on the right
4. Select in the right list and press `Enter`, double-click, or click **Run**

Option double-click reveals the script in the Finder instead of running it. Double-clicking a folder in the left list opens that folder in the Finder.

Keyboard:

| Key | Action |
|---|---|
| Down | Move from the keyword field to the file name list |
| Enter | Run the selected script (works wherever the focus is) |
| Option + double-click | Reveal in the Finder instead of running |
| Double-click a folder | Open that folder in the Finder |
| Click the × in the keyword field | Clear the keyword and drop the filter |

### Options

**Keyword buttons**

Script names are split into words, and the most frequent ones are laid out as buttons. `SmartDistributorPalette.jsx` yields `Smart` and `Distributor`. Camel case, hyphens, underscores and digits are all treated as separators. `Palette` always comes first regardless of its count (it is hidden when no file matches).

The buttons are **recomputed on every filter change**. Words the query already covers are dropped, since pressing them would narrow nothing, so what remains is the set of useful next steps.

```
(no keyword)   469 files  Text  Smart  Align  Artboard  Group …
  -> click Text
text           126 files  Auto  Type  Area  Leading  Kerning …
  -> option-click Align
text align       2 files  (no buttons left)
```

| Action | Result |
|---|---|
| Click | Replace the keyword with that word |
| Option + click | Append the word to the current keyword to narrow further |

**Preferences** lets you change how the buttons are chosen.

| Field | Meaning | Default |
|---|---|---|
| Occurrences | Minimum number of files a word must appear in | 4 |
| Keywords | Maximum number of buttons | 10 |

The number fields step to the next whole number with the stepper buttons on their left or the arrow keys, or to the next multiple of ten with shift. Settings survive a restart.

**Include subdirectories**

When off, folders more than one level below the target folder are dropped from the list. This is aimed at hiding nested backup folders.

```
root/
├ Foo.jsx              shown
├ artboard/            shown
│  ├ Bar.jsx           shown
│  └ backup/           excluded
│     └ Bar-v2.jsx     hidden
```

**Remember the search**

The checkbox under the keyword buttons. When on, the keyword, the **Include subdirectories** state, the **Full path** state in Preferences and both list selections carry over to the next time you open the launcher (on by default). The list selections are dropped when the target folder changes.

They carry over only until Illustrator quits. When you close it with the box off, nothing is kept and the launcher opens in its initial state next time, with **Remember the search** turned back on.

**Preferences dialog**

Opened with the **Preferences** button. It holds the target folder and the keyword button rules together.

| Item | Meaning |
|---|---|
| Target folder | Shows the current path. **Change Folder** picks a new one |
| Full path | When off, the home folder is abbreviated to `~` |
| Occurrences / Keywords | The keyword button rules described above |

Changing the folder and pressing OK rebuilds the list against the new folder.

### Notes

- The launcher window itself does not show the target folder. Open **Preferences** to see where you are pointed
- Option double-click reveals the file with the Automator app at `/Applications/RevealInFinder.app` when it is installed. Without it, or outside macOS, it just opens the enclosing folder
- With the helper app `/Applications/OpenInFileViewer.app` installed, files and folders are shown in Path Finder when it is running, and in Finder otherwise (both Option double-click and double-clicking a folder). It takes priority over RevealInFinder.app. Build it from [helpers/OpenInFileViewer.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/OpenInFileViewer.applescript) with `osacompile -o /Applications/OpenInFileViewer.app helpers/OpenInFileViewer.applescript`. Revealing a file in Path Finder asks for Automation permission the first time
- If this launcher itself lives inside the target folder, it is left out of the list
- File names written only in Japanese produce no buttons on the first row, since the extractor looks for ASCII words
- The second row takes runs of katakana and runs of kanji (two characters or more) from the descriptions as words, skipping a few generic ones (`スクリプト`, `選択`, `指定`, `複数`). Each row shows only the buttons that fit the dialog width
- When no script in the folder has a description, the launcher opens with a single file-name column and up to two rows of English keyword buttons. Set `SHOW_DESCRIPTION_COLUMN` at the top of the script to `false` to always use this layout and skip reading the descriptions
- Descriptions are read from the `var SCRIPT_DESCRIPTION_JA = "…";` line near the top of each script. Scripts without that line and `.jsxbin` files show an empty column. Long file names are cut short with "..." (the search still uses the full name)
- The target folder and keyword settings are stored in `Folder.userData/illustrator-scripts/AiScriptLauncher.json` (the former Illustrator preferences `AiScriptLauncher.*` are read once). The only other file the script writes is the session file described in the next bullet
- While **Remember the search** is on, the keyword, the “Include subdirectories” and “Full path” states and the list selections carry over until Illustrator quits. They are stored in `AiScriptLauncher.session.txt` in the temp folder, tagged with the creation time of the session lock file Illustrator writes at launch, so a restart changes that time and brings back the defaults (macOS only)
- On launch the script turns `ShowExternalJSXWarning` off, so running scripts from outside the Scripts folder does not raise a warning every time. This preference applies to Illustrator as a whole

### Article

- [Introducing ScriptLauncher (note, in Japanese)](https://note.com/dtp_tranist/n/n86fe7e6251ec)

### Related articles

- [【Illustrator】スクリプトファイルの格納場所と実行方法](https://note.com/dtp_tranist/n/n9de5e22a4854) — where to keep script files, and five ways to run them
- [【Illustrator】面倒くさがり屋さんのためのスクリプトの管理と実行](https://note.com/dtp_tranist/n/n5da05c2e8c4e) — managing scripts on cloud storage and running them with Keyboard Maestro

Both cover where scripts should live and how to run them without a launcher.

### Reference

Revealing a file with it selected in the Finder (option double-click) uses the Automator bridge published in [「真の「Finderで表示」をイラレでも」 by 自分用メモ (@mute_racoon3631)](https://note.com/mute_racoon3631/n/n9e0e08f5d5f7).

ExtendScript has no way to reveal a file with selection, so the path is handed to an Automator app through a temporary file.

### Update History

- v1.7.6 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.5 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.7.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.3 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.2 (2026-11-09) After closing with **Remember the search** off, the checkbox is back on the next time you open the launcher. It used to stay off until Illustrator quit, which made it easy to miss that nothing was being remembered
- v1.7.1 (2026-11-09) When no script in the folder has a description (`SCRIPT_DESCRIPTION_JA`), the launcher opens without the description column (a single file-name column, with up to two rows of English keyword buttons). Set `SHOW_DESCRIPTION_COLUMN` at the top of the script to `false` to always use this layout
- v1.7.0 (2026-11-09) Split the file name list into two columns; the right column shows each script's description (`SCRIPT_DESCRIPTION_JA`), which the keyword search now covers. Drag the header divider to resize the columns. Keyword buttons now take two rows: English words from the file names on the first, and up to eight frequent Japanese words from the descriptions on the second
- v1.6.2 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.6.1 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.6.0 (2026-10-01): With the helper app OpenInFileViewer.app, files are revealed and folders opened in Path Finder while it is running
- v1.5.4 (2026-10-01): Fixed palette scripts run from the launcher closing right away instead of staying open
- v1.5.3 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.5.2 (2026-10-01): The launcher and Preferences dialogs now open via the shared part (98% opacity, placement that avoids the selection, position memory within a run). Unified the window and panel margins and spacing with the shared layout part
- v1.5.1 (2026-09-28): The button row is now built with the shared part. Settings are now saved through the shared part (stored in Folder.userData/illustrator-scripts/AiScriptLauncher.json)
- v1.5.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.4.3 (2026-09-27): “Palette” now always leads the keyword buttons whenever a matching file exists
- v1.4.2 (2026-08-31): Added “Remember the search”. While it is on, the keyword and the list selections carry over between runs within an Illustrator session
- v1.4.1 (2026-08-27): Added a clear (×) button to the keyword field
- v1.4.0 (2026-08-26): Switched to two side-by-side lists; added keyword buttons, Finder reveal and the Preferences dialog
- v1.0.0 (2025-11-13): Initial release
