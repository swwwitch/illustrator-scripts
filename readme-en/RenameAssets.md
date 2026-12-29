# Rename graphic styles, brushes, swatches and symbols in bulk

[![Direct](https://img.shields.io/badge/Direct%20Link-RenameAssets.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/RenameAssets.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RenameAssets.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Renames graphic styles, brushes, swatches and symbols in bulk using a find-and-replace pair entered in the dialog.
- A preview (triggered by the button, not while typing) shows the result beforehand, and Cancel reverts it.

### Main Features

- Find and replace, with regular expression and ignore-case options
- Switch the target collection (styles / brushes / swatches / symbols) with radio buttons
- For graphic styles only, a multi-select filter narrows the styles to rename
- Duplicate names are avoided automatically by appending (2), (3), and so on
- Default names wrapped in square brackets are skipped
- Dialog opacity and position can be adjusted
- Japanese and English localization

### Process Flow

1. Choose the target collection, the find and replace strings, and the options (regex, case) in the dialog
2. For styles, narrow the target styles with the multi-select filter if needed
3. Press Preview to apply the names to the panel temporarily (safely restorable from a snapshot)
4. Click OK to commit, or Cancel to revert

### Notes

- There is no live preview while typing; the preview runs only when the button is pressed.

### Update History

- v1.0.13 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250820): Initial version
- v1.0.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.3 (20260928): The button row is now built with the shared part; Cancel moved to the right
- v1.0.4 (20260929): Dialog opacity changed to 98%
- v1.0.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.0.6 (20260930): Dropped the script's own rightward shift of the dialog on first open
- v1.0.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.0.8 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.0.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.10 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.11 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

### Script info

- Version: v1.0.9
