# Generate rules and backgrounds matching the text frames

[![Direct](https://img.shields.io/badge/Direct%20Link-TableMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/TableMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TableMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Generates rules and backgrounds that match the appearance — position, width and line count — of the selected text frame.

The text itself, including tabs, styles and tab stops, is never touched.

### Features

- Modes: rectangle border, no border, or one rectangle per line
- Vertical rules are placed using the existing tab stops

### Usage

1. Select the text frame.
2. Run the script.
3. Choose the mode and the options, then run it.

### Notes

- Because the text is untouched, the rules do not follow later text edits — regenerate them instead.

### Article

https://note.com/dtp_tranist/n/n4eaa14098858

### Update History

- v1.1.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (2026-01-24)
- v1.0.2 (2026-09-22): Fixed the stroke width not being converted, so no rules were created, when the ruler unit was H, ft and similar units. Fixed Vertical rules skipping some columns when a paragraph had a tab stop at 0. Internal cleanup
- v1.1.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.2 (2026-09-28): The button row is now built with the shared part
- v1.1.3 (2026-09-29): Dialog opacity changed to 98%
- v1.1.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.1.5 (2026-09-30): Dropped the script's own rightward shift of the dialog on first open. Button rows with only right-side buttons are now centered
- v1.1.6 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.1.7 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.8 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.11 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.1.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.13 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
