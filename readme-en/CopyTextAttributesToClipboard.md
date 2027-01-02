# Save the character and paragraph attributes

[![Direct](https://img.shields.io/badge/Direct%20Link-CopyTextAttributesToClipboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/CopyTextAttributesToClipboard.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CopyTextAttributesToClipboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Reads the character and paragraph attributes of the selected text, taking the first character as the reference, and stores them.

They are stored in `$.global.FontClipboard` inside the persistent "FontClipboard" engine, ready for ApplyTextAttributesFromClipboard.jsx to apply.

### Features

- Font (PostScript name, family, style), font size, leading, auto leading
- Tsume, tracking, auto-kerning (value and display name), proportional metrics
- Composition direction and justification (value and display name)

### Usage

1. Select the source text (a partial selection with the Type tool is fine).
2. Run the script.
3. Apply the values with ApplyTextAttributesFromClipboard.jsx.

### Notes

- The first character of the selection is used as the reference.
- The stored values live in `#targetengine "FontClipboard"` and are lost when Illustrator quits.

### Update History

- v1.3.14 (2027-01-02) The dialog now shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.3.13 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3.0 (2026-05-21)
- v1.3.2 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.3 (2026-09-28): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure. The button row is now built with the shared part
- v1.3.4 (2026-09-29): Dialog opacity changed to 98%
- v1.3.5 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.3.6 (2026-09-30): Button rows with only right-side buttons are now centered
- v1.3.7 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.3.8 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.3.9 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.3.10 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.11 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.3.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
