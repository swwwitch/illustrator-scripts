# Swap objects

[![Direct](https://img.shields.io/badge/Direct%20Link-SwapNearestItemWithDialogbox.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SwapNearestItemWithDialogbox.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwapNearestItemWithDialogbox.md)


[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that swaps the position of a selected object with the nearest object in a specified direction (right, left, up, or down), maintaining a natural visual layout.
- Supports special handling for multi-selection and considers widths, heights, and gaps.

### Main Features

- Swap based on shortest distance in four directions
- Adjust positions naturally considering widths, heights, and gaps
- Special handling for manual swaps with two selections
- Japanese and English UI support

### Process Flow

1. Check document and selected objects
2. Find the nearest object in the specified direction
3. Swap positions considering sizes and gaps
4. Handle multi-selection with center or edge-based swaps

### Update History

- v1.0.11 (2027-01-02): The dialog now shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.0.10 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250610): Initial release
- v1.0.1 (20250612): Added exclusion of group/compound path children and lock support
- v1.0.2 (20250613): Refactored with getCenter() and getSize()
- v1.0.3 (20250614): Added temporary group handling for multiple selection
- v1.0.4 (20250615): Removed temporary grouping, cleaned up logic
- v1.0.5 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%. Clip groups are measured by their masks (hidden parts no longer count when searching and swapping)
- v1.0.6 (20260929): Dialog opacity changed to 98%
- v1.0.7 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.0.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.9 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)