# Create guides by direction, position and unit


[![Direct](https://img.shields.io/badge/Direct%20Link-NewGuideMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/NewGuideMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/NewGuideMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---


### Overview

- Script to create guides in Illustrator by specifying direction, position, unit, and target (canvas or artboard) via dialog

<img alt="" src="https://www.dtp-transit.jp/images/ss-688-986-72-20250713-213605.png" width="70%" />

### Features

- Create horizontal or vertical guides
- Specify position and margin (bleed)
- Unit selection (px, pt, mm)
- Auto get initial unit from preferences
- Step values with the stepper buttons or the up/down keys (to the next whole number, 1.5 → 2; Shift to the next multiple of 10)

### Flow

1. Show dialog
2. Input settings
3. Create guide on OK

### Change Log

- v1.4.5 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250713): Initial version
- v1.1 (20250714): Added layer selection and repeat functionality
- v1.2.1 (20260706): Extracted dialog-window creation into a helper, added a locale-aware colon, appended colons to input labels, two-column layout with a bottom button bar, consolidated units into a shared dropdown + per-field unit labels, reverted the canvas ruler-origin offset (fixed misplacement from coordinate-space mismatch), deduplicated UI with helpers (addPanel/addColumnGroup/addLabeledField), added tooltips to key fields, trimmed unused symbol cases
- v1.2.2 (20260817): Restore the "_guide" layer on cancel (remove the empty layer this run created, put back an existing layer's lock state), warn only once when the active layer is locked, cap the repeat count at 1000, and handle H/V in the capture phase so the letter never lands in a numeric field. Also trimmed the header to an overview + README pointer, added README links and the article URL to the basic-info block, split user settings from layout constants, extracted colors / stroke widths / the layer name into constants, added JSDoc to every function, aligned names with the naming rules (`L()` → `getLabel()` and friends), split the preview and dialog-building code into smaller functions, and merged the duplicated target-switch and H/V handlers
- v1.3.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.3.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.2 (20260928): The button row is now built with the shared part
- v1.3.2 (20260928): Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.3.3 (20260929): Dialog opacity changed to 98%
- v1.3.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.3.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.3.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.3.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.0 (2026-10-06) Length fields now hold their unit ("10 mm"); values typed in another unit (such as "1in") and arithmetic are converted to the field's unit
- v1.4.1 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.4.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.3 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.4.4 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)
