# Register fill colors as a swatch group in layout order

[![Direct](https://img.shields.io/badge/Direct%20Link-SwatchGroupFromSelection.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/SwatchGroupFromSelection.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwatchGroupFromSelection.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Extracts the fill colors of the selected objects in layout order (left to right, top to bottom) and registers them as a swatch group.

### Features

- Groups, compound paths and text are processed recursively
- Stroke colors are collected as well
- Every extracted color is registered as a global (process) color

### Usage

1. Select the objects whose colors you want to extract.
2. Run the script.

### Notes

- `SwatchGroupFromSelection.jsx`, `SwatchGroupFromSelection-v2.jsx` and `スウォッチグループ.jsx` are identical files.

### Update History

- v1.3.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3 (2026-01-28)
- v1.3.1 (2026-09-19): Removed an unused function (no change in behavior)
- v1.3.2 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.3.3 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
