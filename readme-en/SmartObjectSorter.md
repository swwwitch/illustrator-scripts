# Sort the selection from a dialog

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartObjectSorter.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/sort/SmartObjectSorter.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartObjectSorter.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- A dialog-based Illustrator tool to sort selected objects by "Height", "Width", "Opacity", "Color", or group text numbers, and align/distribute them horizontally or vertically.
- Fully customizable with real-time preview for direction, criteria, order, spacing, and width/height unification.

### Main Features

- Sort by height, width, opacity, color, or numbers (text inside groups)
- Auto-detect or choose horizontal/vertical direction
- Adjust spacing (even, tight, custom)
- Unify width or height (max/min)
- Simple alignment options (left/center/right, top/middle/bottom)
- Japanese and English UI support

### Process Flow

1. Configure criteria, direction, and options via dialog
2. Sort selected objects based on chosen criteria
3. Preview alignment and spacing in real time
4. Apply or cancel to revert to original positions

### Original / Acknowledgements

Inspired by:
- m1b https://community.adobe.com/t5/illustrator-discussions/script-that-sorts-items-in-selection/m-p/14413701#M396923
- John Wundes https://github.com/johnwun/js4ai/blob/master/organize.jsx

This software includes components developed by wundes.com and its contributors.
Full license: http://www.wundes.com/js4ai/copyright.txt

### Update History

- v0.1.12 (2027-01-02): The dialog now shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v0.1.11 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v0.0.1 (20240603): Initial release
- v0.0.2 (20240604): Adjusted alignment feature
- v0.0.3 (20240604): Fixed vertical center alignment, disabled auto preview
- v0.0.4 (20240604): Added width/height unification and UI improvements
- v0.1.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v0.1.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v0.1.2 (20260928): The button row is now built with the shared part
- v0.1.3 (20260929): Dialog opacity changed to 98%
- v0.1.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v0.1.5 (2026-10-01): Removed the hand-written dialog centering; the shared part now handles the position. Unified the window and panel margins and spacing with the shared layout part
- v0.1.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v0.1.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v0.1.8 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v0.1.9 (2026-12-07) Fixed alignment always using the geometric bounds even with Preview Bounds turned on
- v0.1.10 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)