# Apply a kinsoku preset

[![Direct](https://img.shields.io/badge/Direct%20Link-AiSetKinsoku.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/AiSetKinsoku.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSetKinsoku.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Applies a kinsoku (line-breaking) preset to the selected text.

### Usage

1. Select the text.
2. Run the script.
3. Pick the kinsoku preset and apply it.

### Notes

- The preset order and the value passed to `paragraphAttributes.kinsoku` are set in the user settings at the top of the script.

### Update History

- v1.0.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0
- v1.0.1 (2026-09-27): Renamed the dialog and panel titles, added English UI and tooltips
- v1.0.2 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.3 (2026-09-29): Dialog opacity changed to 98%
- v1.0.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.0.5 (2026-10-01) Replaced the button row with the shared part and removed the hand-written dialog centering. Unified the window and panel margins and spacing with the shared layout part
- v1.0.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.0.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.8 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

