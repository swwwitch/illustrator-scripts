# Apply the graphic style named "temp_style"

[![Direct](https://img.shields.io/badge/Direct%20Link-apply--temp--style--or--last.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/apply-temp-style-or-last.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/apply-temp-style-or-last.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Applies the existing graphic style named "temp_style" to the selected objects.

### Usage

1. Register a graphic style named `temp_style` (register-temp-style.jsx can do this).
2. Select the objects you want to style.
3. Run the script.

### Notes

- When `temp_style` does not exist, the most recently used style is applied instead.
- Original idea: [@comsk (asa me)](https://qiita.com/comsk/items/87161b2b7d2336b161c4) and [Gorolib Design](https://gorolib.blog.jp/archives/73930467.html)

### Update History

- v1.1.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.0
- v1.1.1 (2026-09-19): Tidied up internal names (no change in behavior)
- v1.1.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
