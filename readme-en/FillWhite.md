# Set the fill to white and the stroke to None

[![Direct](https://img.shields.io/badge/Direct%20Link-FillWhite.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/FillWhite.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FillWhite.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Clears the appearance of the selected objects, then sets the stroke to None, the fill to white and the opacity to 100%.

### Features

- Clears the appearance, removing effects and any added fills and strokes
- Sets the stroke to None, the fill to white (K0 in CMYK, R255 G255 B255 in RGB) and the opacity to 100%
- Also sets the document's default fill and stroke the same way, so objects you draw next use them too

### Usage

1. Select the objects.
2. Run the script.

### Notes

- Because the appearance is cleared, effects, added fills and strokes, and graphic styles are lost.
- Groups and text objects get no fill (only their opacity is set to 100%).

### Update History

- v1.0.2 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.1 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.0 (2026-10-31): Initial release
