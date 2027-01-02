# Import graphic styles from an AI file

[![Direct](https://img.shields.io/badge/Direct%20Link-ImportGraphicStyles.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/ImportGraphicStyles.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ImportGraphicStyles.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- The Choose File... button picks an AI file and imports the graphic styles defined in it
- Radio buttons are generated automatically from the imported style names, and the chosen style is applied to the selection
- The chosen file is remembered and reused on later runs, until another file is picked with the button
- Option-click Choose File... or the file name to reveal the source file in Finder (or Path Finder when it is running)

### Process Flow

1. Select the target objects and run the script
2. If a file is remembered, its styles are imported and shown as radio buttons
3. Picking another file with Choose File... re-imports it and refreshes the radios
4. Choose a style and click Apply to apply it to the selected objects

### Notes

- During import the content is pasted onto a temporary `// _imported` layer and deleted as soon as the graphic styles are registered (nothing changes visually, even with Paste Remembers Layers turned on)
- A source file that is already open is left open
- The source file path is stored in `Folder.userData/illustrator-scripts/ImportGraphicStyles.json` (the former `swwwitch_ImportGraphicStyles.txt` is read once), not inside the script
- The radios are generated from the graphic style names in the source file; the default style at index 0 is excluded

### Article

[Managing graphic styles with a script in Illustrator (Japanese)](https://note.com/dtp_tranist/n/n0b929db4a4ad)

### Update History

- v1.8.5 (2027-01-02) Fixed the script name and version at the bottom left of the window, and "DTP Transit" at the bottom right, not being shown
- v1.8.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.8.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.8.2 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.8.1 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.8.0 (2026-11-01) Option-clicking Choose File... or the file name now reveals the source file in Finder. Fixed the source file being closed without saving when it was already open. Fixed pasted content staying in the document when Paste Remembers Layers is on. Fixed the selection being lost after a cancel, which also kept the dialog from moving off the selection. Running with characters selected by the Type tool now shows a warning instead of doing nothing. Revised the dialog wording (Apply Graphic Style, Source File, Choose File...) and show the full path in the file name tooltip
- v1.7.11 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.7.10 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.9 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.7.8 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.7.7 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.7.6 (20260930): Button rows with only right-side buttons are now centered
- v1.7.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.7.4 (20260929): Dialog opacity changed to 98%
- v1.7.3 (20260928): The button row is now built with the shared part. Settings are now saved through the shared part (stored in Folder.userData/illustrator-scripts/ImportGraphicStyles.json)
- v1.7.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.0 (20260701): Replaced the hard-coded source file with a Load Styles button (remembered in `Folder.userData`), generated the radios from the imported style names, and removed the fixed style names
- v1.6.0 (20260701): Removed search, add and the candidate list; the script now imports the style chosen by radio button when needed and applies it to the selection
- v1.5.0 (20260701): Structured the localization, wrapped everything in an IIFE, added a shared panel helper, tidied names, split the import flow into functions, and removed duplicated code
- v1.4 (20250815): Switched to a standard ListBox, dropped the delete option, added category radios and a search button, and unified the paste target
- v1.3 (20250815): Added a category column and a category dropdown when adding
- v1.2 (20250815): Allowed CANDIDATES to be loaded from an external TSV
- v1.1 (20250815): Recorded the delete option in CANDIDATES

### Script info

- Version: v1.8.0
