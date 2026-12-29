# Build rules automatically from pasted rectangles

[![Direct](https://img.shields.io/badge/Direct%20Link-CenterLineConnectorFromRect.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/path/CenterLineConnectorFromRect.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CenterLineConnectorFromRect.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Builds rules (a grid or a frame) automatically from rectangles pasted in from Excel or similar
- Depending on how the lines relate to each other it also grids, joins and merges them

### Main Features

- Optional center-lining, rotation correction, exclusion rules, grid mode and outer-frame rectangles
- Previews the result on the artboard while the dialog is open (on by default)
- Stroke weight follows Illustrator's `strokeUnits` and the short-edge threshold follows `rulerType`, with display values and internal point conversion handled in one place
- Finishing passes include unifying stroke weights, picking a representative value or a fixed one, converting to print black, and grouping
- An IIFE structure separates UI construction, event wiring, value reading and the execution flow for maintainability
- Unstable Illustrator DOM operations (move, remove, selection, and so on) go through safe helpers
- Results are built on a dedicated working layer, avoiding dependence on locked layers

### Update History

- v1.8.6 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (2025-06-12): Initial release
- v1.6.0 (2026-04-27): Separated the UI structure, reorganized unit handling, added safe-operation helpers, cleaned up naming, and added a dedicated output layer
- v1.6.5 (2026-04-27): Improved the UI structure (added a post-processing panel, reorganized options, improved labels) and refined the output layer design
- v1.7.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.7.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.2 (2026-09-28): The button row is now built with the shared part
- v1.7.3 (2026-09-29): Dialog opacity changed to 98%
- v1.7.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.7.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.7.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.7.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.8.0 (2026-10-21) Added Preview, which shows the result on the artboard while the dialog is open
- v1.8.1 (2026-10-29) The default custom stroke width (0.25 pt) is now shown in the stroke unit (with a mm stroke unit it was taken as 0.25 mm)
- v1.8.2 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.8.3 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.8.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.8.5 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

### Script info

- Version: v1.8.1
