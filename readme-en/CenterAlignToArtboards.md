# Center objects on their own artboards

[![Direct](https://img.shields.io/badge/Direct%20Link-CenterAlignToArtboards.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/CenterAlignToArtboards.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CenterAlignToArtboards.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Centers each selected object on the artboard it sits on. Objects on several artboards can be handled in one go.

### Main Features

- Turn Vertical Center and Horizontal Center on or off separately
- Uses the artboard each object overlaps most (or the nearest one if it overlaps none)
- Aligns text with Align to Glyph Bounds, so the visible letters are centered
- Horizontal Center also center-justifies single-line text
- Restores the selection and the active artboard afterward

### How to Use

1. Select the objects to align
2. Run the script and choose Vertical Center and/or Horizontal Center
3. Click OK

### Notes

- Objects are centered one by one, not as a set, so objects on the same artboard end up overlapping. Group them first to keep their relative positions
- Horizontal Center sets kerning at the start of centered point text lines to center them optically
- With characters selected by the Type tool, the whole text object is aligned
- The check boxes are remembered until you quit Illustrator

### Update History

- v1.0.6 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.5 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.4 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (shared part updated)
- v1.0.3 (2026-11-05): Moved the version from the title bar to the bottom left of the dialog box, small and dimmed (shared part added)
- v1.0.2 (2026-10-16): Right-only button rows are now centered when the dialog box's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.1 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-10-03): Initial version
