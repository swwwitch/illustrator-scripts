# Distribute swatch colors across the selection

[![Direct](https://img.shields.io/badge/Direct%20Link-AutoApplySwatches.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/AutoApplySwatches.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AutoApplySwatches.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- A script that applies colors from selected swatches or all process swatches to selected objects or text.
- You can choose to apply colors sequentially or randomly, and assign colors per character or per object.

### Main Features

- Uses selected swatches from the Swatches panel or all process swatches
- Colors individual characters for single text frame
- Colors objects in order when multiple objects are selected
- Colors the fill, stroke, or both (in different colors) of each path and character, matching what it already has; zero stroke widths become 1 pt
- Skips locked and hidden objects, even inside groups
- Random shuffle if there are more than 3 colors
- Japanese and English UI support

### Process Flow

1. Check document and selection
2. Get swatches (if none selected, use all process swatches)
3. Apply colors per character for single text, or in order for multiple objects
4. Shuffle randomly if needed

### Original / Acknowledgements

Inspired by sort_by_position.jsx by shspage  
https://gist.github.com/shspage/02c6d8654cf6b3798b6c0b69d976a891

### Update History

- v1.2.4 (2027-01-02): Locked and hidden objects are now skipped, even inside groups
- v1.2.3 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20241103): Initial version
- v1.0.1 (20250625): Supported all process swatches when no swatches are selected
- v1.0.2 (20260927): Internal cleanup (the Japanese error message now uses a full-width colon)
- v1.0.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.0 (2026-10-20) When only lines are selected, colors are applied to the strokes (zero widths become 1 pt)
- v1.2.1 (2026-10-21) Each object and text is colored on its fill only, stroke only, or both in different colors, matching what it already has
- v1.2.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)