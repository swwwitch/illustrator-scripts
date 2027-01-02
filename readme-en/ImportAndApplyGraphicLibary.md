# Import graphic styles from a library and apply them

[![Direct](https://img.shields.io/badge/Direct%20Link-ImportAndApplyGraphicLibary.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/ImportAndApplyGraphicLibary.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ImportAndApplyGraphicLibary.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Lists the graphic styles in an Illustrator file (the library) kept beside the script, and applies the one you choose to the selected objects.

### Main Features

- Shows the graphic styles of the library in the Style menu
- Imports styles missing from the document automatically
- Opens and closes the library file automatically
- Remembers the last style you chose until you quit Illustrator

### How to Use

1. Put `graphiclibraryzoomin.ai` in the same folder as the script
2. Select objects and run the script
3. Choose a Style and click Apply

### Notes

- Importing brings in every style in the library, not just the one you chose
- The script cannot run when the active layer is locked or hidden
- Importing uses Copy, so the clipboard contents change
- To use another file as the library, change `GRAPHIC_LIBRARY_NAME` at the top of the script

### Update History

- v1.0.14 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.13 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.12 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (shared part updated)
- v1.0.11 (2026-11-05): Moved the version from the title bar to the bottom left of the dialog box, small and dimmed (shared part added)
- v1.0.10 (2026-10-16): Right-only button rows are now centered when the dialog box's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.9 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-09-20): Initial version
