# Align the selection's edges or center horizontally

[![Direct](https://img.shields.io/badge/Direct%20Link-GroupEdgeAlignCENTERX.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/single-function/GroupEdgeAlign-7/GroupEdgeAlignCENTERX.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/GroupEdgeAlignCENTERX.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Takes the edges or the center of the selected objects and aligns them to the horizontal center.

The target is the edge of the active artboard, or a matching guide. The direction is taken from the filename.

### Features

- When `USE_GUIDES` is true, a guide for the chosen direction is looked up and snapped to according to `GUIDE_SEARCH_MODE`
- Falls back to the artboard edge when no matching guide exists
- When `USE_GUIDES` is false, it always aligns to the artboard edge

### Usage

1. Select the objects to align.
2. Run the script.

### Notes

- The center options never use guides; they always align to the center of the artboard.
- Use GroupEdgeAlign.jsx to pick the direction from a dialog.

### Update History

- v1.0.6 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (2025-04-06)
- v1.0.2 (2026-09-27) : Alert messages are now localized for English. An invalid GUIDE_SEARCH_MODE is reported even when the document has no guides
- v1.0.3 (2026-09-29) : Clip groups are measured by their masks, now also when nested inside a group (hidden parts are left out)
- v1.0.4 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.4 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.5 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
