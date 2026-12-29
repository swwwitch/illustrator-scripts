# Align vertically while toggling glyph bounds

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartVerticalAlign.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SmartVerticalAlign.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartVerticalAlign.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Aligns objects vertically — top, center or bottom — while toggling Align to Glyph Bounds for point text and area text. Every checkbox and radio button refreshes the preview, so you can compare the result with and without glyph bounds before committing.

### Main Features

- Toggle Align to Glyph Bounds for point type and area type independently
- Choose the alignment position (top, center, bottom)
- A Preview Bounds toggle decides whether strokes and effects count toward the bounds
- Every checkbox and radio button refreshes the preview immediately
- Hotkeys (T / M / B) switch the alignment position
- Japanese / English UI

### Usage

1. Select the objects you want to align.
2. Run the script.
3. Set Align to Glyph Bounds and the alignment position, check the preview, and click OK.

### Options

**Align to Glyph Bounds**

| Item | Description |
| --- | --- |
| Point Text | Align to Glyph Bounds for point type (preference `EnableActualPointTextSpaceAlign`) |
| Area Text | Align to Glyph Bounds for area type (preference `EnableActualAreaTextSpaceAlign`) |

Area Text is dimmed when the selection is point type, and Point Text is dimmed when it is area type.

**Alignment**

| Item | Description |
| --- | --- |
| Top | Align to the top |
| Center | Align to the center |
| Bottom | Align to the bottom |

**Preview Bounds**

| Item | Description |
| --- | --- |
| Preview Bounds | When ON, strokes and effects count toward the bounds (preference `includeStrokeInBounds`). Default OFF |

**Hotkeys**

| Key | Description |
| --- | --- |
| T / M / B | Top / Center / Bottom |

### Notes

- Text frames, paths, groups and compound paths are treated as alignable objects.
- The defaults depend on the selection: Bottom for text only, Center when text and shapes are mixed or when only shapes are selected.
- The checkboxes write Illustrator's preferences directly. Cancel does not restore their previous state.
- Alignment runs through Illustrator's menu commands, so every action — keyboard shortcuts included — is recorded in the undo history.

### Article

https://note.com/dtp_tranist/n/n9ee716675032

### Update History

- v1.1.16 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.15 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)
- v1.1.14 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.13 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.1.12 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.11 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.10 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.9 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.8 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.1.7 (2026-09-30) Dropped the script's own rightward shift of the dialog on first open. Button rows with only right-side buttons are now centered
- v1.1.6 (2026-09-30) Fixed an error when running with characters selected by the Type tool
- v1.1.5 (2026-09-29) Dialog opacity changed to 98%
- v1.1.4 (2026-09-28) Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.1.4 (2026-09-28) The button row is now built with the shared part
- v1.1.3 (2026-09-28) The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.1 (2026-09-03) Fixed the preview not updating when Align to Glyph Bounds is turned back OFF; moved alignment positions, shortcuts and preference keys into tables; cleaned up naming and structure
- v1.1 (2025-08-04) Adjusted the logic used when the dialog opens
- Initial release (2025-08-04)

### Script info

- Version: v1.1.11
- First release: 2025-08-04
- Last updated: 2026-10-04
