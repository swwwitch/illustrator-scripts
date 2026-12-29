# Extend lines through adjacent anchors across the artboard

[![Direct](https://img.shields.io/badge/Direct%20Link-ExtendLines.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/ExtendLines.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExtendLines.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Takes pairs of adjacent anchor points from the paths in the selection — groups and compound paths included — and draws each as a construction line extended across the drawing area.

### Features

- With Straight on, only straight segments are used; with it off, only curved ones
- Arc to circle: estimates a circle from a Bézier segment. When the segment is not a true arc, the Arc option chooses ignore / chord / extended chord
- Stroke weight follows the "strokeUnits" preference (default equivalent to 0.1 mm)
- With preview on, the lines are drawn on a temporary layer while the dialog is open and removed when it closes

### Usage

1. Select the paths.
2. Run the script.
3. Set the options and run it.

### Notes

- When the selection does not intersect the active artboard, a virtual rectangle four times the selection's width and height is centered on it, and the lines are drawn within that.

### Update History

- v1.1.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (2026-02-28)
- v1.1.0 (2026-09-27) : Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.1 (2026-09-28) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.2 (2026-09-28) : The button row is now built with the shared part. Clip groups are now measured by their mask
- v1.1.3 (2026-09-29) : Dialog opacity changed to 98%
- v1.1.4 (2026-09-30) : Fixed an error when running with characters selected by the Type tool
- v1.1.5 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

