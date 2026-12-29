# Generate a type scale from a base size and a ratio

[![Direct](https://img.shields.io/badge/Direct%20Link-TypeScaler.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/TypeScaler.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TypeScaler.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Generates a type scale from a base font size and a ratio
- Applies the sizes to the selected text, or builds a specimen
- A preview confirms the sizes immediately

### Main Features

- Builds the size list from the ratio
- Applies a font size to the selected text
- Generates specimen text at several sizes
- Shows labels in the current unit

### Update History

- v1.3.13 (2026-12-30): Fixed a possible error when the font of the selected text cannot be read
- v1.3.12 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.3.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.2 (20260929): Dialog opacity changed to 98%
- v1.3.3 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.3.4 (2026-10-01): The button row now uses the shared part, and the dialog position is left to the shared part. Unified the window and panel margins and spacing with the shared layout part
- v1.3.5 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.3.6 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.7 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.3.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

### Script info

- Version: v1.3.7
