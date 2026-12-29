# Adjust leading and placement up or down from a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartDistributorPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SmartDistributorPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartDistributorPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A persistent palette that combines DistributeDownFromTop.jsx and DistributeUpFromTop.jsx.

Each press of the cross buttons (↑ / ← 0 → / ↓) applies one step to whatever is selected at that moment.

### Usage

1. Select the objects or text.
2. Run the script to open the palette.
3. Press the cross buttons to adjust.

### Notes

- The document work is sent to the main engine over BridgeTalk, so one click equals one undo.
- The palette is a resident script: after editing the code, close the palette before running it again.

### Update History

- v1.1.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.13 (2026-12-15) The selection and the preferences (Keyboard Increment, Size/Leading) are now asked of Illustrator itself when you return to the palette (if reading them failed, the dimmed buttons could stay as they were when the palette opened)
- v1.1.12 (2026-12-15) Sorting top to bottom and left to right no longer uses a method that can misorder in Illustrator (the fixed edge could land on a different object and break the layout). The palette now tells you when the selection is not enough or the change failed. Text selected with the Type tool no longer stops the palette
- v1.1.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.1.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.7 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.1.6 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.6 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.5 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.1.4 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.3 (2026-09-29) Esc now closes the palette (also while typing)
- v1.1.2 (2026-09-29) The worker source sent to the main engine is now trimmed at an end marker, so adding code before it can no longer break the script
- v1.1.1 (2026-09-28) Settings are now saved through the shared part (stored in `~/Library/Application Support/illustrator-scripts/SmartDistributorPalette.json`; the old settings are carried over once)
- v1.1.0 (2026-09-27) Added stepper buttons to the Custom distance field. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.0.3 (2026-09-26) Renamed the file from `SmartDistributor.jsx` to `SmartDistributorPalette.jsx`.
- v1.0.2 (2026-09-19) Merged the misspelled duplicate `SmartDistributer.jsx`
- v1.0.1
