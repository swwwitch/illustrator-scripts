# Set the fill color from RGB values on the clipboard

[![Direct](https://img.shields.io/badge/Direct%20Link-SetFillColorFromClipboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/SetFillColorFromClipboard.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SetFillColorFromClipboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Sets the document's fill color from copied RGB values such as "204,225,179". No dialog box appears.

### Main Features

- Reads comma-separated RGB values (0–255, decimals allowed)
- Sets the fill color used for the objects you draw next
- Restores the selection afterward

### How to Use

1. Copy RGB values from a web page, spreadsheet or similar
2. Run the script in Illustrator

### Notes

- Copy a single piece of text that contains only the RGB values
- The script cannot run while you are editing text
- The values are read by pasting them temporarily, so the clipboard holds an Illustrator text object afterward

### Update History

- v1.0.3 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.2 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.1 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-09-23): Initial version
