# Turn on auto leading for every line

[![Direct](https://img.shields.io/badge/Direct%20Link-ApplyLeadingPerTextFrameAUTO.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/ApplyLeadingPerTextFrameAUTO.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ApplyLeadingPerTextFrameAUTO.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Turns on auto leading for each line of the selected text frames.

### Usage

1. Select the text frames.
2. Run the script.

### Notes

- A partial selection (a TextRange) is normalized to its parent text frame.
- It only enables auto leading; the font sizes are not inspected.
- Use ApplyLeadingPerTextFramePalette.jsx to specify a percentage.

### Update History

- v1.0.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0
- v1.0.1 (2026-09-19): Tidied up internal names (no change in behavior)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
