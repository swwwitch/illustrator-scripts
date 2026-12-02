# Export action sets as .aia files

[![Direct](https://img.shields.io/badge/Direct%20Link-ExportActions.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/ExportActions.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExportActions.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Exports every registered action set to an `Illustrator_Actions` folder on the Desktop as `.aia` files.
- The folder is created automatically when missing.

### Usage

1. Run the script
2. The exported action sets are listed in an alert

### Notes

- Cannot run on Illustrator versions where `app.actionSets` is unavailable.
- Characters that are illegal in filenames are replaced with `_`.

### Update History

- v1.0.2 (2026-09-27) Alerts and the result report now switch between Japanese and English
- v1.0.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
