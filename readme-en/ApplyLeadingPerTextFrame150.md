# Recalculate leading from the line's first characters (150%)

[![Direct](https://img.shields.io/badge/Direct%20Link-ApplyLeadingPerTextFrame150.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/ApplyLeadingPerTextFrame150.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ApplyLeadingPerTextFrame150.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Recalculates the leading of each line in the selected text frames from the font size of the first few characters, and applies it.

The leading is fixed at 150%.

### Usage

1. Select the text frames.
2. Run the script.

### Notes

- A partial selection (a TextRange) is normalized to its parent text frame.
- The adjustment changes the auto-leading percentage rather than the leading value itself.

### Update History

- v1.0.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0
- v1.0.1 (2026-09-19): Tidied up internal names (no change in behavior)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
