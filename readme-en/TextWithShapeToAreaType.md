# Convert point text, path text or shape plus text into area type

[![Direct](https://img.shields.io/badge/Direct%20Link-TextWithShapeToAreaType.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/TextWithShapeToAreaType.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TextWithShapeToAreaType.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Converts point text, text on a path, or a shape plus text into area text while preserving the appearance.

### Usage

1. Select the text, and the shape if you want to use one as the frame.
2. Run the script.
3. Set the options and apply.

### Notes

- TextWithShapeToAreaTypeSimple.jsx is a lighter variant that handles point text and text on a path only.

### Update History

- v1.3.16 (2027-01-02) Fixed the script name and version at the bottom left of the window, and "DTP Transit" at the bottom right, not being shown
- v1.3.15 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.3.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.3.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.8 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.3.7 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.3.6 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.3.5 (2026-09-30) Button rows with only right-side buttons are now centered
- v1.3.4 (2026-09-30) Fixed an error when running with characters selected by the Type tool
- v1.3.3 (2026-09-29) Dialog opacity changed to 98%
- v1.3.2 (2026-09-28) Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure. The button row is now built with the shared part. Settings are now saved through the shared part (stored in Folder.userData/illustrator-scripts/TextWithShapeToAreaTypeStyles.json)
- v1.3.1 (2026-09-28) The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.2.0 (2026-07-01)
