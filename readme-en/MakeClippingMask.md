# Create or release a clipping mask

[![Direct](https://img.shields.io/badge/Direct%20Link-MakeClippingMask.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/MakeClippingMask.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/MakeClippingMask.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Creates or releases a clipping mask, depending on what is selected.

### Features

- Releases and deletes an existing clipping mask, ungrouping as needed
- Creates a new clipping mask for placed and raster images
- With one placed image and one path selected, uses that path as the mask
- With several paths selected, uses the frontmost one as the mask
- Leaves the resulting clipping mask selected

### Usage

1. Select the objects.
2. Run the script.

### Update History

- v1.0.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (2025-04-03)
- v1.0.1 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.0.2 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
