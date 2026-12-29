# Apply saved text attributes to the selection

[![Direct](https://img.shields.io/badge/Direct%20Link-ApplyTextAttributesFromClipboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/ApplyTextAttributesFromClipboard.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ApplyTextAttributesFromClipboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Applies the text attributes saved by CopyTextAttributesToClipboard.jsx to the current text selection.

The values are read from `$.global.FontClipboard` in the persistent "FontClipboard" engine, so the two scripts together work as copy-and-paste for formatting.

### Features

- Four panels: font and size / leading, kerning-related settings, paragraph attributes, and fill plus graphic style
- A checkbox per attribute decides whether it is applied (only font is on by default)
- The fill-and-graphic-style panel is exclusive (none / fill / graphic style)

### Usage

1. Copy the attributes with CopyTextAttributesToClipboard.jsx.
2. Select the target text (a partial selection with the Type tool is fine).
3. Run the script, tick the attributes to apply, and click OK.

### Notes

- With a partial selection in text-edit mode, only that range is changed.
- With several text frames selected, the same attributes are applied to each of them.
- The values travel through `#targetengine "FontClipboard"`, so they are lost when Illustrator quits.

### Update History

- v1.3.13 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3.1 (2026-05-21)
- v1.3.3 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.4 (2026-09-28): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure. The button row is now built with the shared part
- v1.3.5 (2026-09-29): Dialog opacity changed to 98%
- v1.3.6 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.3.7 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.3.8 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.3.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.10 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.11 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

