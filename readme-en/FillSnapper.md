# Snap the bounding box to the nearest reference edge

[![Direct](https://img.shields.io/badge/Direct%20Link-FillSnapper.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/FillSnapper.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FillSnapper.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Classifies the current selection into items to move and snap references, then snaps each item's bounding box to the nearest reference line.

Paths are transformed at the anchor level, so child paths inside clipping groups are handled too.

### Usage

1. Select both the objects to move and the rules to snap to.
2. Run the script.
3. Set the tolerance and the snap distance, then run it.

### Options

**Line detection tolerance**

How thin a path has to be before it is treated as a horizontal or vertical line.

**Maximum snap distance**

How far from an edge a reference line may sit and still attract it. 0 means no distance limit.

### Update History

- v1.1.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.1
- v1.1.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.2 (2026-09-28): The button row is now built with the shared part
- v1.1.3 (2026-09-29): Dialog opacity changed to 98%
- v1.1.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.1.5 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

