# Relink missing images from a chosen folder

[![Direct](https://img.shields.io/badge/Direct%20Link-RelinkMissingLinks.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/RelinkMissingLinks.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RelinkMissingLinks.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Detects missing linked images and relinks them automatically from a folder you choose, matching by file name.

### Features

- Finds every missing link in one pass
- The source folder is chosen in a dialog
- Matching mode selectable as exact match including extension, name only, or extension-preferred

### Usage

1. Open the document with the missing links.
2. Run the script.
3. Choose the source folder and the matching mode.

### Notes

- Links with no matching file are left untouched.

### Update History

- v1.4.17 (2027-01-02) The main dialog now also shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.4.16 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4 (2025-08-02)
- v1.4.3 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.4 (2026-09-28): The button row is now built with the shared part
- v1.4.5 (2026-09-29): Dialog opacity changed to 98%
- v1.4.6 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.4.7 (2026-09-30): Button rows with only right-side buttons are now centered
- v1.4.8 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.4.9 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.4.10 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.4.11 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.12 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.4.13 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.4.14 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.15 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

