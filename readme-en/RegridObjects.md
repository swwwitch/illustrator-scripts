# Re-space a roughly gridded selection

[![Direct](https://img.shields.io/badge/Direct%20Link-RegridObjects.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/RegridObjects.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RegridObjects.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

<img alt="Regrid Objects dialog" src="../png/ss-446-920-144-20260929-193008.png" width="40%" />

### Overview

- Assumes the selected objects are roughly arranged in a grid, and re-lays them out using horizontal and vertical spacing values.
- Always-on preview. Values are typed directly into the fields, or stepped with the stepper buttons left of each field or with Up/Down (to the next whole number, 1.5 → 2; to the next multiple of ten with Shift; by 0.1 with Option).
- Spacing is entered in the current ruler unit (mm / pt / px, and so on) and converted to points internally; the unit is shown inside the fields.
- The slider below the fields also changes the spacing (from 0 up to the largest object width or height; Shift-drag snaps to 10s). It works while Link is on.
- The auto icon (magic wand) to the right of the fields re-measures the horizontal and vertical gaps from the layout when the dialog opened, and turns Link off when they differ. The initial horizontal value is also measured as the median gap between columns.
- Existing groups (including clip groups) are treated as a single object with one bounding box, rather than being broken apart. Clip groups are measured by their mask (path, compound path or text), and groups that contain clip groups leave out the hidden parts.
- Objects are not grouped automatically afterwards; they simply stay selected.
- The dialog switches between Japanese and English automatically (`$.locale`).
- The link icon to the right of the fields mirrors the horizontal value into the vertical one.
- Brick: offsets every other row horizontally by half a pitch.
- Honeycomb: used together with Brick, it shifts odd rows by half of (width + horizontal spacing) and scales the row height to 0.75, producing a honeycomb layout (the vertical value still applies).
- Rows and columns are detected from overlapping extents, so objects of different sizes and shapes (such as headings and captions) stay in their rows and columns.
- Brick and honeycomb arrangements (rows offset by half a pitch and overlapping vertically) have their staggered columns merged, so a 2 × 2 honeycomb is re-laid out as two columns even with Force Grid off.
- Force Grid: instead of inferring columns from position, it assigns (row, column) top to bottom and left to right.
- Align in Cell: a 3×3 picker sets where each object sits within its cell (column width × row height); top left by default.
- Transpose is a toggle: on, it swaps rows and columns while tolerating gaps; off, it returns to the pre-transpose state. When two objects would land in the same cell, it shows an alert and turns itself off.
- Transposing a single row into a single column, and vice versa, is supported.
- Keyboard shortcuts: B Brick, Shift+B Honeycomb, G Force Grid, S Transpose, L Link (they also work while typing in the gap fields).
- Each preview lays the objects out again from where they were when the dialog opened. After OK, a single Undo reverts the script; Cancel leaves nothing in the Undo history.

Example with objects of different sizes and shapes (sample text and font names selected separately; detected as 4 rows × 3 columns)

<img alt="Sample text and font names of different sizes arranged in a grid" src="../png/ss-1342-980-144-20260929-193154.png" width="60%" />

### Update History

- v1.9.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.9.3 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)
- v1.9.2 (2026-12-15) Fixed brick and honeycomb arrangements being detected with twice as many columns, leaving horizontal gaps, when Force Grid is off
- v1.9.1 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.9.0 (2026-12-02)
  - Added a gap slider
  - Added an auto icon that re-measures the horizontal and vertical gaps from the layout when the dialog opened
  - Added keyboard shortcuts (B Brick, Shift+B Honeycomb, G Force Grid, S Transpose, L Link)
  - Reworked how the preview is reverted, so work done before the script ran can no longer be undone by mistake
  - When rows and columns cannot be swapped, the alert appears once and Transpose turns off
  - Clip groups are measured by their mask through the shared part, now including text masks and groups that contain clip groups
  - The initial horizontal gap is the median gap between columns
  - Renamed "レンガ状" to "レンガ" in the Japanese UI
  - Bare numbers typed into the fields get the field's unit, and ft/in ruler units are read correctly (shared part update)
- v1.8.8 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.8.7 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.8.6 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.8.5 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.8.4 (2026-10-03): Units now appear inside the numeric fields; removed the unit from the panel title
- v1.8.3 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.8.2 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.8.1 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.8.0 (2026-09-29): Rows and columns are now detected from overlapping extents, so objects of different sizes and shapes no longer break the grid. Center in Cell became Align in Cell (a 3×3 picker) and works without Force Grid. A non-numeric gap reverts to the previous value; the V label also dims while Link is on; code cleanup
- v1.7.3 (2026-09-29): Dialog opacity changed to 98%
- v1.7.2 (2026-09-28): The button row is now built with the shared part
- v1.7.1 (2026-09-28): Replaced the Link checkbox with a link icon
- v1.7.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.6.2 (2026-09-25): Fixed Force Grid moving objects to the top of the artboard, renamed the dialog to "Regrid Objects", clarified the message shown when transposing puts two objects in one cell, and tidied the code
- v1.6.0 (2026-07-08): Added Center (a sub-option of Force grid), made Transpose a toggle that reverts when off, added ruler-unit input (mm / pt / px, converted to points internally), and tidied the apply functions and their naming
- v1.0 (2025-10-31): Always-on preview, linked values (vertical dimmed), and arrow-key stepping

### Article

https://note.com/dtp_tranist/n/n08861d0e40c3

### Script info

- Version: v1.9.2
