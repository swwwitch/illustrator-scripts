# Delete the "Guides Preview for Trim View" layer

[![Direct](https://img.shields.io/badge/Direct%20Link-RemoveTrimViewGuideLayer.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/RemoveTrimViewGuideLayer.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RemoveTrimViewGuideLayer.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Finds the "Guides Preview for Trim View" layer, unlocks and unhides it, removes it, and reports the result in an alert.

### Usage

1. Open the target document.
2. Run the script.

### Notes

- A quick tool for clearing the preview layer left behind by Trim View.
- A leading `*` and surrounding whitespace in the layer name are ignored when matching.
- If no match is found, or the removal fails, that is reported in the alert too.

### Update History

- v1.0.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0
- v1.0.1 (2026-09-27): Messages now appear in English on English systems; the no-document message was reworded
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
