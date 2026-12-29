# Convert type on a path back into point type

[![Direct](https://img.shields.io/badge/Direct%20Link-DetachPathText.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/DetachPathText.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/DetachPathText.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Converts the selected type on a path back into point type, preserving the contents, paragraph attributes and character attributes as far as possible.
A dialog appears for the text formatting and the path options.
The original text path shape is duplicated, and stroke attributes (1pt black, or no stroke) are applied according to the dialog.

### Usage

1. Select the type on a path
2. Run the script

### Script info

- Version: v1.0.17

### Update History

- v1.0.21 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.20 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.19 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.18 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.17 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.16 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.15 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.0.14 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.0.13 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.0.12 (2026-09-30) Button rows with only right-side buttons are now centered
- v1.0.11 (2026-09-30) Fixed an error when running with characters selected by the Type tool
- v1.0.10 (2026-09-29) Dialog opacity changed to 98%
- v1.0.9 (2026-09-28) The button row is now built with the shared part
- v1.0.8 (2026-09-28) The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
