# Swap the center positions of two objects

[![Direct](https://img.shields.io/badge/Direct%20Link-swap--2--objects.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/swap-2-objects.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/swap-2-objects.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Swaps the center positions of two selected objects.
- Ordinary objects use `visibleBounds`; clip groups use the `geometricBounds` of their mask path.

### Usage

1. Select the two objects you want to swap
2. Run the script

### Notes

- Warns when the selection is not exactly two objects.

### Update History

- v1.1.5 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250802): Initial version
- v1.1 (20250802): Use the mask path of clip groups as the reference
- v1.1.2 (20260927): Alerts are shown in English on English systems. Shows an alert instead of running while text is selected with the Type tool
- v1.1.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
