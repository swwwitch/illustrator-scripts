# Shuffle artboards into a grid

[![Direct](https://img.shields.io/badge/Direct%20Link-RandomizeArtboards.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/RandomizeArtboards.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RandomizeArtboards.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Shuffles all artboards into a grid with a fixed number of columns.

### Usage

1. Open the document.
2. Run the script.

### Notes

- The column count is set by `GRID_COLUMNS` (default 4) and the spacing by `ARTBOARD_GAP` (default 100 pt).
- Shows a warning and exits when no document is open.

### Update History

- v1.0.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.1 (2026-09-27) The alert is now localized in English. Renamed the settings to `GRID_COLUMNS` / `ARTBOARD_GAP`
- v1.0
