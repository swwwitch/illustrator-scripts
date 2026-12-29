# Keep the left edge fixed and tighten spacing leftward

[![Direct](https://img.shields.io/badge/Direct%20Link-DistributeLL.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/single-function/DistributeLL.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/DistributeLL.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Keeps the leftmost of the horizontally arranged selection fixed and moves the rest left by the Keyboard Increment, tightening the spacing.
- The counterpart to DistributeLR.jsx, which widens the spacing instead.

### Usage

1. Select two or more objects
2. Run the script

### Notes

- The step comes from the Keyboard Increment preference (`cursorKeyLength`), stored in points, so no unit conversion is needed.
- Does nothing when fewer than two objects are selected, or when characters are selected with the Type tool.

### Changelog

- v1.3.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3.3 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.2 (2026-09-30): Fixed an error when running with characters selected by the Type tool
