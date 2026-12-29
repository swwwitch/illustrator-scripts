# Set stroke width and arrowheads together

[![Direct](https://img.shields.io/badge/Direct%20Link-SetStrokeAndArrowheads.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/single-function/SetStrokeAndArrowheads.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SetStrokeAndArrowheads.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Sets stroke width and arrowheads (shape, scale and tip alignment for both ends) of the selection at once.
- Arrowheads are not exposed to the Illustrator DOM, so a temporary action (ai_plugin_setStroke) is generated and played.
- The dialog supports preview: stroke width updates through the DOM instantly, arrowhead settings are previewed by playing the action and undoing it.

### Process Flow

1. Verify that a document is open and objects are selected
2. Enter stroke width, arrowheads and tip alignment in the dialog (with preview)
3. Build an .aia (action) source from the entered values
4. Write it as a temporary file, load, play, then discard it

### Notes

- Arrowhead and tip alignment names must match the Illustrator UI labels (language dependent).
- The arrowhead scale keys (asc1 / asc2) are estimated values.

### Update history

- v1.1.12 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.2 (20260928): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure; the failure alert now reads "Could not run the action."
- v1.1.2 (20260928): The button row is now built with the shared part
- v1.1.3 (20260929): Dialog opacity changed to 98%
- v1.1.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.1.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.1.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.1.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.9 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.10 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

### Script info

- Version: v1.1.7
- First release: 2026-07-22
- Last updated: 2026-10-04
