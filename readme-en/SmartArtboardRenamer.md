# Batch rename artboards with a prefix and suffix

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartArtboardRenamer.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/SmartArtboardRenamer.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartArtboardRenamer.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Batch renames artboards by combining a prefix and a suffix with reference text (the frontmost text frame, text on a chosen layer, the original artboard name, or a custom string).
- Every change to the settings refreshes the list on the right as an "Original Name -> New Name" preview.
- Artboards can also be reordered and renamed individually from the same dialog.

### Main Features

#### Rename conditions (left column)

- Token buttons insert elements into the prefix and suffix fields
    - Sequence (1 / 01), file name (#FN), date (#DT, yyyyMMdd), separators (- / _)
    - The "x" button clears the target field
- The number you type is the starting value and increases by 1 per artboard (zero padding such as "01" keeps its digit count)
    - The **first number** found in the prefix or suffix is treated as the sequence, so a fixed string like "A4_" also increments ("A4_" → "A5_" → "A6_")
- Four text source modes
    - **Original Artboard Name**: uses the name as it was when the dialog opened (not the post-Refresh name)
    - **Custom**: uses the entered string (leave it empty for no reference text)
    - **Frontmost Text**: recursively scans layers and groups and uses the first text frame found on each artboard
    - **Layer**: combines text from the selected layer hierarchy (including sublayers and groups)
- Hidden and locked layers and objects are ignored
- Appends "_1", "_2", etc. only when names collide (non-duplicates stay as-is), including collisions with artboards outside the target range
- When artboards overlap, a text frame belongs to the **smallest** artboard containing its center

#### Target artboards (right column, top)

- Choose "All" or "Range" (e.g. "1-3,5"); numbers outside the document are ignored and a reversed range like "5-1" is read as ascending
- Two-way linked with the Reorder / Rename checkboxes (toggling checkboxes updates the range text, and switches to "All" when every row is on)

#### Reorder / Rename (right column, bottom)

- Lists each artboard as "Original Name -> New Name", reflecting the live preview
- Checked rows allow a manual override of the new name (manual edits are never overwritten by the preview)
- Move checked rows with Top / Up / Down / Bottom (rename targets are rebuilt from the reordered positions)
- Option-click a checkbox to toggle all rows on or off
- A scrollbar appears when the document has more than 12 artboards (reordering scrolls to follow the moved rows)

#### Buttons

- **Refresh**: commits the current settings, manual edits, and reordering to the artboards immediately
- **Cancel**: restores the artboard names and order from before the dialog opened

### Process Flow

1. Set the prefix, suffix, text source, and target artboards in the dialog
2. Check the preview in the right column, then reorder or rename rows as needed
3. Use Refresh to commit intermediate results, and OK to apply the final settings

### Not Covered

- When no document is open (the script exits without doing anything)
- Hidden and locked layers and objects (excluded from text collection)
- When the specified layer is missing or hidden (an alert is shown and the rename is cancelled)

### Update History

- v1.5.18 (2027-01-02): Fixed the script name and version at the bottom left of the dialog, and "DTP Transit" at the bottom right, not being shown
- v1.5.17 (2027-01-02): Fixed Refresh renaming a different artboard after a reorder. Fixed "01" numbering wrapping to "00" at the 100th artboard. OK now applies manual names and reordering even when the rename settings are empty, and missing settings are reported before the dialog closes. Fixed artboards possibly shifting when reordering or canceling. OK now picks up a manual name or range that is still being typed. Fixed #FN expanding incorrectly when the file name contains "$&" or "#DT"
- v1.5.16 (2026-12-30): Fixed forced line break characters remaining in names taken from text
- v1.5.15 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250509): Initial version
- v1.0.1 (20250512): Improved layer reference and UI adjustments
- v1.5.2 (20260508): Refresh now commits right-column manual name edits and reorder changes
- v1.5.3 (20260508): On name collisions, the first occurrence now starts at "_1" (non-duplicates remain untouched)
- v1.5.4 (20260807): Unified the preview and rename logic, and cleaned up naming, layout, and comments
- v1.5.9 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
    - Fixed reordering being applied twice on Refresh then OK, which reverted the names of non-target artboards
    - Fixed the right column showing mismatched original names and previews after reordering and refreshing
    - Fixed checked rows targeting the wrong artboards after a reorder
    - Sequence numbers now follow the displayed row order instead of the canvas order when rows are reordered
    - Fixed the range text keeping a stale selection after every checkbox was cleared
    - Cancel now restores the artboard order (rects) as well as the names
    - Added a scrollbar so long artboard lists are no longer clipped
    - Fixed Layer mode joining text inside groups and sublayers twice
    - Fixed duplicate-name avoidance ("_1", "_2") being disabled whenever the prefix or suffix contained a number
    - Fixed Frontmost Text mode picking up another artboard's text when artboards overlap
    - Range input now handles out-of-range, duplicate, and reversed entries safely
- v1.5.5 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.5.6 (20260928): The button row is now built with the shared part
- v1.5.6 (20260928): Target collection now uses the shared part
- v1.5.7 (20260929): Dialog opacity changed to 98%
- v1.5.8 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.5.10 (20261001): Added space below the button row to match Illustrator's own dialogs
- v1.5.11 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.5.12 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.5.13 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.5.14 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

