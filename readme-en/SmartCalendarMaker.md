# Create calendars for a number of months from a base date

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartCalendarMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/SmartCalendarMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartCalendarMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Creates calendars (Monday start) for the given number of months, centered on the artboard, based on a reference date.
- Cell size, month spacing (L/R, U/D) and more are set in the dialog with live preview.
- Japanese national holidays (2020–2035, incl. substitute & citizen's holidays) are supported.

### Script info

- Version: v1.4.8
- First release: 2026-02-15
- Last updated: 2026-10-04

### Update history

- v1.4.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.13 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)
- v1.4.12 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.4.11 (2026-12-07) Fixed the font list cache never being saved across restarts (the script used a Photoshop-only API). The cache is now saved to a file and rebuilt when the number of fonts changes
- v1.4.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.9 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.4.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.7 (2026-10-03) Units now appear inside the number fields; removed the unit from the panel titles and beside the fields
- v1.4.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.4.5 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.4.4 (20260930) : Fixed an error when running with characters selected by the Type tool
- v1.4.3 (20260929) : Dialog opacity changed to 98%
- v1.4.2 (20260928) : Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.4.2 (20260928) : The button row is now built with the shared part
- v1.4.2 (20260928) : In English, removed the extra space after field-label colons
- v1.4.1 (20260928) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.0 (20260927) : Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
