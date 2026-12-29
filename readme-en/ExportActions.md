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

- Illustrator scripting cannot export action sets, so the script reads the action sets saved in the Illustrator preferences file and writes them out.
- Illustrator writes the actions to the preferences file when it quits. To export actions created or changed since the last quit, quit Illustrator once before running the script.
- Characters that are illegal in filenames are replaced with `_`.

### Update History

- v1.0.6 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.2 (2026-09-27) Alerts and the result report now switch between Japanese and English
- v1.0.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.5 (2026-12-07) Fixed the script always stopping with a warning (Illustrator has no app.actionSets). It now reads the action sets saved in the preferences file and exports them
