# Split an image into a grid and turn the pieces into artboards

[![Direct](https://img.shields.io/badge/Direct%20Link-Slice2Artboards.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/Slice2Artboards.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/Slice2Artboards.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Splits selected image or objects into grid pieces using specified rows and columns, masking each piece with a rectangle.
- Each piece can be converted into an artboard automatically.
- Useful for imposition, puzzle layouts, and creating multiple artboards.

![](https://www.dtp-transit.jp/images/ss-826-916-72-20250711-004809.png)

### Features

- Grid splitting with row/column settings
- Offset-based size adjustments
- Aspect ratio presets (A4, Square, US Letter, 16:9, 8:9, Custom)
- Automatic conversion to artboards, naming, zero padding
- Margin setting
- The dialog shows a thumbnail of the slices (the original object, the slices, and the artboards with their names), redrawn as you change the settings

### Workflow

1. Configure grid, aspect ratio, and options in the dialog
2. Generate grid masks on execution
3. Optionally add and rename artboards
4. Delete original artwork (optional)

### After running

After running this script, the expected workflow is:

1. Rearrange artboards using Illustrator's standard features
2. Adjust mask path size using the ResizeClipMask script
https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/ResizeClipMask.jsx

### Notes

- Enter the offset and margin in the ruler unit (with the ruler set to mm, 10 means 10 mm).
- Entering a non-numeric value for the rows or columns stops the run with a message. Setting just one of them to 0 derives it from the aspect ratio of the selection.
- With "Convert to Artboards" enabled, the artboards that existed before the split are removed.
- A multiple selection is grouped and converted to a symbol before being processed.
- Illustrator has no undo-grouping API, so undoing this run takes multiple steps.

### Change Log

- v1.8.6 (2027-01-02): Fixed the script name and version at the bottom left of the window, and "DTP Transit" at the bottom right, not being shown
- v1.8.5 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250710): Initial version
- v1.1 (20250710): Added artboard conversion and options
- v1.2 (20250710): Added shape variations and custom settings
- v1.3 (20250710): Minor adjustments
- v1.4 (20250710): Adjusted aspect ratio options
- v1.5 (20260727): Removed the ineffective `app.undoGroup` assignment (Illustrator has no such property, so the run was never grouped into one undo step)
- v1.6 (20260727): Removed the unused legacy offset helpers (`createOffsetEffectXML` / `applyOffsetPathToSelection`), which were never called and would have thrown on an out-of-scope reference (offsetting is still done by adjusting the rectangle bounds)
- v1.7.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.7.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.2 (20260928): The button row is now built with the shared part
- v1.7.3 (20260929): Dialog opacity changed to 98%
- v1.7.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.7.5 (20260930): Button rows with only right-side buttons are now centered
- v1.7.6 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.7.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.7.8 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.7.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.7.11 (2026-10-29) With the ruler unit set to Ha (H), unit labels now read "H" instead of "Q" (unit handling unified)
- v1.7.12 (2026-10-29) Offset and Margin are now converted from the ruler unit to points (typing 10 with a mm ruler used to apply 10 pt). The defaults keep the same length (-20 pt, 0 pt), shown in the ruler unit
- v1.8.0 (2026-11-15) Added a thumbnail of the slices to the dialog. It redraws as you change the aspect ratio, rows, columns, offset, margin or artboard naming, and shows the artboard name each slice gets
- v1.8.1 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.8.2 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.8.3 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.8.4 (2026-12-30) Fixed names in the thumbnail being measured at the wrong size, which put them off center or left them out even when they fit (shared part updated)
