# Build a title bar whose rule breaks around the text

[![Direct](https://img.shields.io/badge/Direct%20Link-TitleBarLineCut.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/TitleBarLineCut.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TitleBarLineCut.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

With one text frame and one rectangle path selected, builds a title bar whose rule is cut away around the text.

### Features

- Margin, corner radius, fill, notch and stroke weight are set in a dialog
- Japanese / English UI

### Usage

1. Select one text frame and one rectangle path.
2. Run the script.
3. Set the margin and the other options, then click OK.

### Notes

- The margin must be zero or greater.
- Dialog values persist within a session and reset when Illustrator restarts.
- Use TitleBarLineCutSp.jsx when you only need the rule cut, without the bar.

### Update History

- v1.2.15 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.2.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.2.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.2.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.8 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.2.7 (2026-10-01) Removed the custom first-open offset; the shared part now handles the dialog position. Unified the window and panel margins and spacing with the shared layout part
- v1.2.6 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.2.5 (2026-09-30) Button rows with only right-side buttons are now centered
- v1.2.4 (2026-09-30) Fixed an error when running with characters selected by the Type tool
- v1.2.3 (2026-09-29) Dialog opacity changed to 98%
- v1.2.2 (2026-09-28) The button row is now built with the shared part
- v1.2.1 (2026-09-28) The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.2
