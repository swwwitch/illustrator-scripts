# Tile stacked objects horizontally or vertically

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartAlignAndTile.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SmartAlignAndTile.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartAlignAndTile.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Redistributes stacked objects along the horizontal or vertical axis at the spacing you specify. Set a row or column count to tile them.
- Detects the key object set in Illustrator and keeps it in place while the rest are rearranged.
- Every change in the dialog updates the preview, and the preview never pollutes the Undo history.
- Updated: 2026-12-17
- Merges `SmartAlignAndTile-yoko` (horizontal) and `SmartAlignAndTile-tate` (vertical) into one script.

### Main Features

- Choose the tiling direction: horizontal or vertical
- Split into rows (horizontal) or columns (vertical)
- Separate horizontal and vertical spacing (the link icon applies the horizontal value to both)
- Follows the ruler unit (mm, pt, px, Q/H, …)
- Grid layout: cells sized to the largest object, so every cell shares the same width and height
- Vertical alignment (top / middle / bottom / none) and horizontal alignment (left / center / right / none)
- Anchor to the key object (detected automatically; the checkbox is dimmed when none is found)
- Random arrangement, keeping the top-left corner of the whole block in place
- The stepper buttons and the Up/Down keys step the numeric fields to the next whole number (1.5 → 2; Shift snaps to the next multiple of 10); the row/column count is clamped to 1 or more
- Fit to Window zooms so the rearranged objects fill a given share of the window (65% by default; on by default)
- Undo-safe preview and single-step Undo after confirming

### How to Use

1. Select the objects to rearrange. To pin one of them, click it again while the selection is active so Illustrator makes it the key object.
2. Run the script.
3. Set the direction, row (column) count, spacing, alignment and options. The preview updates as you go.
4. Click OK. A single Undo (⌘Z) reverts the whole result.

### Options

- **Direction**: Horizontal lays objects out left to right and wraps by row count; Vertical lays them top to bottom and wraps by column count.
- **Align (vertical)**: snaps to top, middle or bottom. "None" leaves the vertical position alone and only applies the row/column offset.
- **Align (horizontal)**: snaps to left, center or right. "None" leaves the horizontal position alone.
- **Anchor to key object**: makes the key object the origin of the layout. It stays where it is, and the other objects follow to its right (horizontal) or below it (vertical). Dimmed when no key object can be detected.
- **Use preview bounds**: ON uses visibleBounds (stroke and effects included), OFF uses geometricBounds. Illustrator's preference is toggled while the dialog is open and restored on both OK and Cancel.
- **Grid**: places objects on a grid whose cell matches the largest object. Turning it on defaults both axes to centered.
- **Random**: shuffles the order. The top-left corner of the block stays put. OK keeps the order shown in the preview; turn Random off and on again to reshuffle.
- **Link** (the link icon to the right of the fields): applies the horizontal spacing to the vertical one (the V field is dimmed while it is on).
- **Fit to Window**: centers the view and zooms so the rearranged objects fill the given share (10-100%) of the window, refitting whenever a setting changes. Cancel restores the original view; OK keeps the fitted view.

### Notes

- The alignment along the tiling direction (horizontal when tiling horizontally, vertical when tiling vertically) only matters once the cell is larger than the object, so it is dimmed unless Grid is on.
- The key object is detected by running the four align commands and finding the object that never moves. Objects shift briefly during the probe, and the attempt is left in the Undo history.
- No key object is reported when only one object is selected, or when several candidates remain.
- When the item count is not divisible by the row/column count, the remainder is spread over the earlier lanes, so the requested number of rows/columns is always used.

### Original Idea

John Wundes
Distribute Stacked Objects v1.1
https://github.com/johnwun/js4ai/blob/master/distributeStackedObjects.jsx

Gorolib Design
https://gorolib.blog.jp/archives/77282974.html

### note

- [【Illustrator】複数のオブジェクトを整列・タイル配置するスクリプト updated｜DTP Transit 別館](https://note.com/dtp_tranist/n/nf426908d8bcd)

### Update History

- v2.2.2 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v2.2.1 (2026-12-17) Fixed Random confirming a different order from the preview. The order now stays the same while other settings change, and is reshuffled only when Random is turned on again
- v2.2.0 (2026-12-17) Added Fit to Window (on by default): zooms so the rearranged objects fill a given share of the window; Cancel restores the original view
- v2.1.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v2.1.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v2.1.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v2.1.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v2.1.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v2.1.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v2.1.8 (2026-10-03): Units now appear inside the numeric fields; removed the unit from the panel title
- v2.1.7 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v2.1.6 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v2.1.5 (2026-09-30): Dropped the script's own rightward shift of the dialog on first open
- v2.1.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v2.1.3 (2026-09-29): Dialog opacity changed to 98%
- v2.1.2 (2026-09-28): The button row is now built with the shared part
- v2.1.2 (2026-09-28): Clip groups are measured by their masks (hidden parts no longer count when tiling)
- v2.1.1 (2026-09-28): Replaced the Link checkbox with a link icon
- v2.1.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v2.1.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v2.0.0 (2026-09-06): Merged `SmartAlignAndTile-yoko` (v1.7.1) and `SmartAlignAndTile-tate` (v1.8) into one script with a direction switch. The key object now acts as the origin of the layout, "None" was added to both alignment rows, and the lane band is unified on the largest item size. Also fixed the Shift+Down snap, the row/column count clamping, the lane distribution (the requested count is always used) and the preference restore.

---

### Script info

- Version: v2.2.2
