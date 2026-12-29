# Register the appearance as a graphic style

[![Direct](https://img.shields.io/badge/Direct%20Link-RegisterGraphicStyleWithText.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/RegisterGraphicStyleWithText.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RegisterGraphicStyleWithText.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Registers the appearance of the selected object as a graphic style, using the selected text's content as the style name.

### Features

- Accepts one text frame plus one object at the top level of the selection
- Also accepts a single group containing one text frame plus one object
- With several groups selected, each group is processed in turn
- An existing style with the same name is removed first, so repeated runs never create duplicates

### Usage

1. Select a text frame and the object whose appearance you want to register.
2. Run the script.

### Notes

- The text content becomes the style name, so keep it short and unique.
- Use register-temp-style.jsx when you want a fixed style name instead.

### Update History

- v1.1.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.0
- v1.1.1 (2026-09-28): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure
- v1.1.2 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.1.3 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
