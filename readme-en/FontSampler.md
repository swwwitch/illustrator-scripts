# Render your text in every installed font

[![Direct](https://img.shields.io/badge/Direct%20Link-FontSampler.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/FontSampler.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FontSampler.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Renders the text you type in every installed font
- Applies 30 fonts, as many as fit the artboard, or all fonts, depending on the chosen mode
- In All mode, new artboards are added automatically when the fonts no longer fit

### Main Features

- Enter the sample text in a dialog
- Choose the display mode with radio buttons
- Lay the fonts out in a grid
- Show a progress bar in All mode

### Update History

- v1.0.12 (2027-01-02): The dialog now shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.0.11 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250806): Initial release
- v1.0.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.3 (20260929): Dialog opacity changed to 98%
- v1.0.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.0.5 (2026-10-01): The button row now uses the shared part, and Cancel/OK now work reliably. Unified the window and panel margins and spacing with the shared layout part
- v1.0.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.0.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.8 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.9 (2026-10-29) Rewrote a nested ternary as if/else so the count option (30, artboard, all) is applied as chosen
- v1.0.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
