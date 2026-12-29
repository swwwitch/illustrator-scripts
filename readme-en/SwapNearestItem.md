# Swap places with the nearest object in a given direction

[![Direct](https://img.shields.io/badge/Direct%20Link-SwapNearestItem.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SwapNearestItem.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwapNearestItem.md)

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

### note

- [【Illustrator】ひとつ選ぶだけ！直近オブジェクトとサクサク配置を入れ替えるスクリプト（＋2つ選択しているときには入れ替え）｜DTP Transit 別館](https://note.com/dtp_tranist/n/n21a03e135423)

### Update History

- v1.0.9 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250610): Initial release
- v1.0.1 (20250612): Added exclusion of group/compound path children and lock support
- v1.0.2 (20250613): Refactored with getCenter() and getSize()
- v1.0.3 (20250614): Added temporary group handling for multiple selection
- v1.0.4 (20250615): Removed temporary grouping, cleaned up logic
- v1.0.5 (20260919): Reorganized the internals (the search direction is now set with SEARCH_DIRECTION under User Settings, swappable types are listed in one table, names revised; no change in behavior)
- v1.0.6 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.7 (2026-11-14): Renamed the search-direction setting to SW_DIRECTION, an SW_ variable that VectorKeys and similar tools can override at run time (no change in behavior)
- v1.0.8 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
