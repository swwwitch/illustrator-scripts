# Toggle mask-edit mode or create a clipping mask

[![Direct](https://img.shields.io/badge/Direct%20Link-ClipEditMask.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/ClipEditMask.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ClipEditMask.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Enters mask-edit mode when the selection is a clipping group, and otherwise builds a clipping mask for each cluster of overlapping objects.

### Usage

1. Select a clipping group, or the objects you want to mask.
2. Run the script.

### Notes

- When the selection is not a clipping group, objects are clustered by overlap and one mask is made per cluster.

### Update History

- v1.0.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0
- v1.0.1 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.0.2 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
