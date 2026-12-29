# Read the selection as a table and generate fills and rules

[![Direct](https://img.shields.io/badge/Direct%20Link-tabularize.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/tabularize.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/tabularize.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Interprets the selection as a table grid and generates fills and rules, both horizontal and vertical.

### Features

- Fill: plain / zebra / joined along rows / header row only
- Options: gutter (in ruler units), treat the first row as a header
- Rules: vertical rules as none / between columns only / all; drawn joined when the gutter is 0
- Presets: apply a typical combination in one click

### Usage

1. Select the objects that form the table.
2. Run the script.
3. Set the fill and rule options, then run it.

### Notes

- Text is duplicated and outlined for measurement only; the original text stays editable.
- Dialog values are restored within a session and reset when Illustrator restarts.

### Update History

- v1.3.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.2.3
- v1.3.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.3.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.2 (2026-09-28): The button row is now built with the shared part. Settings are now saved through the shared part (stored until Illustrator quits). Fixed the Preview label and the tooltips showing their key names
- v1.3.3 (2026-09-29): Dialog opacity changed to 98%
- v1.3.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.3.5 (2026-10-01) Removed the custom first-open offset so the shared part handles the position, and aligned the button row with the standard form. Unified the window and panel margins and spacing with the shared layout part
- v1.3.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.3.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.8 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.3.9 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.10 (2026-12-07) Fixed the wrong value used to bring the temporary calculation layer to the front
- v1.3.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
