# Normalize Excel artwork into a usable table

[![Direct](https://img.shields.io/badge/Direct%20Link-ExcelTableNormalizer.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/ExcelTableNormalizer.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExcelTableNormalizer.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Normalizes Illustrator artwork that came from Excel so that it is easier to work with as a table.

### Features

- Releases clipping masks and deletes small stray objects such as error indicators
- Moves text to a dedicated layer (`_text_all`) and removes duplicate text
- Per-column alignment chosen in a dialog (left / center / right, with auto-detection)
- Converts text to a print-ready black
- Infers columns from the rule grid and shows column samples
- Extracts and adjusts cell backgrounds on a dedicated layer (`_cell_rectangle`), equalizing heights when needed
- Converts rectangular rules to center lines, with even distribution, merged-cell support and column-width preservation

### Usage

1. Open the document containing the table pasted from Excel.
2. Run the script.
3. Set the per-column alignment and run it.

### Notes

- Color-mode menu commands are run at startup so that later color assignments behave consistently.
- The script rebuilds the artwork substantially, so duplicating the file beforehand is recommended.

### Update History

- v1.2.14 (2027-01-02) The main dialog now also shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.2.13 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.0 (2026-04-30)
- v1.2.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.2.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.2 (2026-09-28): Fixed the stroke width being applied unconverted, as if in pt, when the stroke unit was H, picas, feet and the like. The button row is now built with the shared part
- v1.2.3 (2026-09-29): Dialog opacity changed to 98%
- v1.2.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.2.5 (2026-10-01) The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.2.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.2.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.8 (2026-10-29) Rewrote a nested ternary as if/else so the chosen placement mode is applied
- v1.2.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.12 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

