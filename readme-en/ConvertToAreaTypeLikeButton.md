# Create and adjust area type

[![Direct](https://img.shields.io/badge/Direct%20Link-ConvertToAreaTypeLikeButton.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/ConvertToAreaTypeLikeButton.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ConvertToAreaTypeLikeButton.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A tool to create and adjust area type from point text, path text, shapes, or existing area type.

Depending on the selection it converts to area type automatically and opens the adjust dialog.

- Point / path text only → convert to button style (width ×1.2, height ×1.6)
- Text + shape → fill the shape (as area type) with the text
- Area type only → open the adjust dialog directly

### Adjust dialog

- Set font size, or auto-shrink to the largest fitting size via "Make overset"
- Change frame size (width / height)
- Left / right indent (linkable with the link icon) and outer spacing
- Justification and vertical alignment are always centered
- Preview is always on and reflects changes instantly
- Number fields step with the stepper buttons on their left or the arrow keys (to the next whole number, 1.5 → 2; Shift to the next multiple of 10; Option by 0.1)

### Notes

- Vertical centering uses a frame-alignment action that is loaded temporarily and removed automatically on exit, so nothing is left behind in the Actions panel.

### Update history

- v1.1.15 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.8 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.1.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.1.6 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.1.5 (20260930): Button rows with only right-side buttons are now centered
- v1.1.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.1.3 (20260929): Dialog opacity changed to 98%
- v1.1.2 (20260928): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure. The button row is now built with the shared part
- v1.1.1 (20260928): Replaced the Link checkbox with a link icon. The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.12 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.13 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

### Script info

- Version: v1.1.10
