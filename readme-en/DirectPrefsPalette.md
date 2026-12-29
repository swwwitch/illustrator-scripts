# Change the constrain angle and keyboard increment

[![Direct](https://img.shields.io/badge/Direct%20Link-DirectPrefsPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/DirectPrefsPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/DirectPrefsPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A palette for changing the "constrain angle" preference (the angle used when the Shift key is held)
and the keyboard increment (the arrow-key step), and for toggling guide/grid visibility and locking.
See the README for details.

### Script info

- Version: v1.1.12

### Update History

- v1.1.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.11 (2026-12-15) Clicking a button again before the previous change finishes is now ignored (a toggle used to switch back while the status said it was toggled). Running the script again now closes the open palette before opening a new one. A keyboard increment of 0 is no longer applied (it stopped the arrow keys from moving anything).
- v1.1.10 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.1.9 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.8 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.7 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.6 (2026-10-29) Fixed the keyboard-increment presets not following the ruler unit (mm 1, 5, 10; pt 1, 6, 12; px 0.1, 1, 8). With the ruler unit set to Ha (H), the unit now reads "H" instead of "Q"
- v1.1.5 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.1.4 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.3 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.1.2 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.1 (2026-09-29) Esc now closes the palette (also while typing)
- v1.1.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.0.3 (2026-09-26) Renamed the file from `DirectPrefs.jsx` to `DirectPrefsPalette.jsx`.
- v1.0.2 (2026-09-25) The palette reference is now kept in the persistent engine so CloseAllPalettes.jsx can close it.
