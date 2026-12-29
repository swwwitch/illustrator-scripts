# Start a text appearance from a new fill

[![Direct](https://img.shields.io/badge/Direct%20Link-StartTextAppearance.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/StartTextAppearance.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/StartTextAppearance.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Clears the appearance of the selected objects, sets the character fill to None, and adds a new fill.

Use it as the starting point for building a text appearance.

### Features

- Clears the appearance, removing effects and any added fills and strokes
- Sets the character fill to None
- Adds a new fill in the Appearance panel, so further fills, strokes and effects can be stacked from there

### Usage

1. Select text objects with the Selection tool.
2. Run the script.
3. In the Appearance panel, set the color and effects of the added fill.

### Notes

- Because the appearance is cleared, effects, added fills and strokes, and graphic styles are lost.
- The steps run through a temporarily loaded action; the action set is unloaded automatically afterwards.

### Update History

- v1.0.2 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.1 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.0 (2026-10-31): Initial release
