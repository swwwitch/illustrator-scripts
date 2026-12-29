# Change Illustrator preferences from a dialog

[![Direct](https://img.shields.io/badge/Direct%20Link-PreferenceManager--unit.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/PreferenceManager-unit.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PreferenceManager-unit.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Lets you change a range of Illustrator preferences from a dialog.
- Units, text settings and transform/align settings are adjusted in a single panel.

### Main Features

- Set units (general, stroke, text, East Asian)
- Keyboard increment and the default corner radius
- Step sizes for type size, leading and baseline shift
- Recent fonts count and font name localization
- Various transform and align options
- Align to glyph bounds setting
- Mode switch (Print pt / Print Q / Onscreen)

### References

https://judicious-night-bca.notion.site/app-getIntegerPreference-e4088e6caef64b3ba5b801d86fba7877

### Update History

- v1.3.12 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250804): Initial version
- v1.1 (20250804): Reworked the dialog into two columns; added units and font settings
- v1.2 (20250804): Fixed the corner-scaling logic
- v1.2.2 (2026-09-19): Merged the overlapping `PreferenceManager.jsx`; added tooltips to every item
- v1.2.3 (2026-09-27): Added tooltips to the unit dropdowns and corrected the "Print (Q)" tooltip to East Asian=H; English field labels now use a single half-width colon (fixed the doubled "Keyboard Increment::"); code cleanup
- v1.3.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.3.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.2 (2026-09-28): The button row is now built with the shared part
- v1.3.3 (2026-09-29): Dialog opacity changed to 98%
- v1.3.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.3.5 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.3.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.3.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.8 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.3.9 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.3.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

### Script info

- Version: v1.3.8
