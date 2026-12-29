# Arrange artboards into a grid

[![Direct](https://img.shields.io/badge/Direct%20Link-GridArrangeArtboards.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/GridArrangeArtboards.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/GridArrangeArtboards.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that parses artboard names and rearranges the artboards as a row/column grid.
- Names that fully match "row number + separator (-, _, x) + column number" are treated as row/column targets (e.g. 1-1, 1_2, 2x1).
- Only when that pattern does not match, "prefix + separator + number" names are treated as prefix targets (e.g. banner-1, iconx3) and placed below the numeric grid, grouped into one row per prefix.
- Objects sitting on an artboard are moved by the same delta as the artboard.

### Main Features

- Spacing panel for column and row gaps; the link icon mirrors the column gap to the row gap
  - Input follows the document ruler unit (rulerType)
  - Default gap is the active artboard width divided by 8, rounded to an integer
  - The ∧∨ buttons and arrow keys step the value to the next whole number (1.5 → 2); Shift snaps to the next multiple of 10, Option steps by 0.1
- Two exception modes for unmatched / duplicate names
  - **Append to current row**: unmatched names go to the end of the most recently matched row (from max column + 1 onward)
  - **Collect in final row**: unmatched names are laid out in the final row in the order they appear
  - The gap is tripled at the boundary into the exception area for clearer separation
- The dialog shows a thumbnail of the rearranged artboards. It redraws as you change the gaps or the unmatched / duplicate handling, with unmatched and duplicate artboards in orange
- "Exclude Locked / Hidden" skips locked or hidden layers and/or objects when moving artwork
- "Reorder in Artboards panel" rebuilds the panel order in ascending row-then-column order
- Column widths and row heights use the per-column / per-row maximum size, so artboards of mixed sizes never overlap
- Runs "Fit All in Window" after processing
- Automatic Japanese / English UI

### Workflow

1. Scan the artboard names and classify them as row/column, prefix-number, or unmatched
2. Set gaps, exception mode, exclusions, and panel reordering in the dialog
3. Assign row/column numbers and compute cumulative offsets from the per-column max width and per-row max height
4. Translate the objects on each artboard first, then apply the new artboard rects (and rebuild the panel order if requested)

### Not Supported

- No open document
- Documents where no name matches the "row-column" or "prefix-number" pattern (an alert is shown and the script exits)
- Row 0, column 0, and number 0 (treated as invalid)
- Numeric-only prefixes (excluded to avoid ambiguity with row/column names)
- Individual items inside a group (groups move as a unit)
- Objects whose center falls outside the original artboard rect
- Locked or hidden layers and objects when the exclusion options are on

### Update History

- v1.3.5 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3.4 (2026-12-30) Fixed names in the thumbnail being measured at the wrong size, which put them off center or left them out even when they fit (shared part updated)
- v1.3.3 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.3.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.1 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.0 (2026-11-15) Added a thumbnail of the rearranged artboards to the dialog (unmatched and duplicate artboards in orange). When no name has the row-column or prefix-number format, the warning now appears before the dialog opens
- v1.2.12 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.11 (2026-10-29) With the ruler unit set to Ha (H), unit labels now read "H" instead of "Q" (unit handling unified)
- v1.2.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.2.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.8 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.2.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.2.6 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.2.5 (20260930): Button rows with only right-side buttons are now centered
- v1.2.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.2.3 (20260929): Dialog opacity changed to 98%
- v1.2.2 (20260928): The button row is now built with the shared part
- v1.2.1 (20260928): Replaced the Link checkbox with a link icon
- v1.2.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.0
