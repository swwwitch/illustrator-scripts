# Rotate Roman characters and apply Tate-Chu-Yoko to 2–3 digit numbers

[![Direct](https://img.shields.io/badge/Direct%20Link-RotateRomanAndTateChuYoko.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/RotateRomanAndTateChuYoko.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RotateRomanAndTateChuYoko.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Applies Standard Vertical Roman Alignment to vertical text and sets half-width numbers of two or three digits in Tate-Chu-Yoko. To rewrite numbers as well, use [VerticalTextFormatter](VerticalTextFormatter.md).

### Main Features

- Applies Standard Vertical Roman Alignment to all of the selected text
- Finds half-width numbers of two or three digits and sets them in Tate-Chu-Yoko
- Works on text inside groups and on characters selected with the Type tool
- Restores the selection afterward

### How to Use

1. Select text (or select characters with the Type tool)
2. Run the script (no dialog box appears)

### Notes

- Single digits, numbers of four or more digits, and full-width numbers are not set in Tate-Chu-Yoko
- Locked or hidden text is skipped
- Change the number of digits with `TCY_MIN_DIGITS` and `TCY_MAX_DIGITS` at the top of the script

### Update History

- v1.0.2 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.1 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.0 (2026-10-15): Initial version
