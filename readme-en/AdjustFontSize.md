# Adjust the font size

[![Direct](https://img.shields.io/badge/Direct%20Link-AdjustFontSize.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AdjustFontSize.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AdjustFontSize.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that adjusts the font size and horizontal / vertical scale of the selected characters.
- The result is shown as a live preview, and Cancel restores the state from before the dialog opened.
- "Reset" discards the adjustments, and option-clicking it unifies a string with mixed sizes to the size of its first character.
- A range selected with the Type tool targets exactly those characters; a text object selected with the Selection tool targets all of its characters.

### Main Features

- Font Size Adjustment
  - Font Size: entered in the ruler unit (the text unit from Preferences)
  - Scale: one value sets both horizontal and vertical scale (%)
  - Apparent: the actual visual size computed as font size × scale (dimmed while the scale is 100%)
  - The stepper buttons left of each field and the arrow keys change the value (to the next whole number rather than by 1, e.g. 1.5 → 2; shift to the next multiple of 10; option by 0.1)
- "Actual ↔ Apparent" button converts between size and scale
  - Each press toggles between baking size × scale into the actual font size at 100% and restoring the previous scaled state
  - Typing a size or scale by hand discards the saved pre-bake state
- "Reset" discards the adjustments and returns to the just-opened state
  - Option-click unifies every selected character to the first character's font size and sets the horizontal / vertical scale to 100%
- On launch the fields show the actual size and scale of the first selected character
- Supports point text and area text, multiple selections, and range selections made with the Type tool
- Automatic Japanese / English UI

### Workflow

1. Read the selected characters and open the dialog with the first character's size and scale as the initial values
2. Apply the font size and scale to the selected characters, previewing on every change
3. OK commits (as a single undo entry); Cancel restores the state from before the dialog opened

### Not Supported

- No open document (the script exits silently)
- No text selected (an alert is shown and the script exits)
- Baseline shift, kerning, tracking, character alignment and auto kerning (use AdjustTextScaleBaseline)

### Update History

- v1.1.12 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20260802): Initial release
- v1.1.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.2 (20260928): The button row is now built with the shared part
- v1.1.3 (20260929): Dialog opacity changed to 98%
- v1.1.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.1.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.1.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.1.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

