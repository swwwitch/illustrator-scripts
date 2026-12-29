# Split area type into point text line by line

[![Direct](https://img.shields.io/badge/Direct%20Link-MimicDynamicText.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/MimicDynamicText.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/MimicDynamicText.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that converts area text to point text, splits it line by line, and repositions each line individually.
- Finally merges the point texts and converts them back into area text for flexible editing.

### Main Features

- Convert area text to point text
- Split by line breaks and create individual point text frames
- Merge multiple text frames back into one
- Convert back to area text and apply auto leading
- Japanese and English UI support

### Process Flow

1. Check if area text is selected
2. Convert to point text, split by line, and reposition
3. Merge split text frames
4. Convert back to area text and adjust

### Update History

- v1.0.5 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250618): Initial version
- v1.0.1 (20250618): Added process to convert back to area text
- v1.0.2 (20260919): Removed unused functions (no change in behavior)
- v1.0.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
