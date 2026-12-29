# Select the paragraph under the cursor

[![Direct](https://img.shields.io/badge/Direct%20Link-AiSelectParagraph.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AiSelectParagraph.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSelectParagraph.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Selects the whole paragraph the text cursor is sitting in.

### Features

- A selection already inside a paragraph is expanded to cover the whole paragraph, even when the trailing return is included
- Paragraphs are split on hard returns (`\r`) only

### Usage

1. Place the text cursor inside the text with the Type tool.
2. Run the script.

### Update History

- v1.0.5 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.1 (2026-07-17)
- v1.0.2 (2026-09-19): Renamed the label lookup to getLabel() (no change in behavior)
- v1.0.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
