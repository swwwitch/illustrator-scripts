# Lay K15% rectangles behind text frames

[![Direct](https://img.shields.io/badge/Direct%20Link-GridTextLayout.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/GridTextLayout.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/GridTextLayout.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Creates K15% rectangles behind selected text frames on a "_bg-rectangle" layer.
- Allows real-time preview while adjusting row/column gaps and region size.

### Main Features

- Auto-detects grid layout from selected text frames
- Adjustable row and column gaps (gutters)
- Customizable region size
- Instant preview updates
- Option to delete background rectangles

### Process Flow

1. Select text frames
2. Auto-detect rows and columns
3. Configure gutters and region size in dialog
4. Preview updates in real time
5. Confirm to finalize

### Update History

- v1.1.15 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250804) : Initial version.
- v1.1.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.1 (20260928): Replaced the Link checkbox with a link icon
- v1.1.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.2 (20260928): The button row is now built with the shared part
- v1.1.3 (20260929): Dialog opacity changed to 98%
- v1.1.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.1.5 (20260930): Dropped the script's own rightward shift of the dialog on first open
- v1.1.6 (2026-10-01) The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.1.7 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.8 (2026-10-03) The number fields now show their unit inside the field; removed the unit from the panel titles. Fixed the gutter and overall-size values always being treated as points regardless of the unit shown (they now use the ruler unit)
- v1.1.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

### Script info

- Version: v1.1.10
