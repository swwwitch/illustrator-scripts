# Switch transform and align preferences from a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-PreferenceManagerForTransformAndAlignPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/PreferenceManagerForTransformAndAlignPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PreferenceManagerForTransformAndAlignPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A persistent palette for switching a range of Illustrator preferences. Every change takes effect the moment you make it.

### Features

- Runs as a palette on a resident engine; writes are delegated to the main engine via BridgeTalk, while reads happen synchronously in place
- Two columns: keyboard increment and transform/align on the left, align-to-glyph-bounds and guides/rulers on the right, with artboard names and borders plus other settings across the bottom
- Changes made elsewhere — in the Preferences dialog, for example — are picked up when the palette is clicked back into focus (except while the Keyboard Increment field has focus, so a value you are typing is not overwritten)

### Usage

1. Run the script to open the palette.
2. Toggle the settings; each one applies immediately.

### Notes

- The palette is a `#targetengine` resident script: after editing the code, **close the palette before running it again**, otherwise the old code keeps running.

### Update History

- v1.7.10 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.9 (2026-12-15) Added ft/in, m, yd and ft to the unit popup (with these ruler units, the unit shown did not match the value). Fixed a value being typed into Keyboard Increment getting overwritten by the saved value when the palette was clicked back into focus. The steppers and Up/Down keys now save on every step (the delayed save never worked)
- v1.7.8 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.7.7 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.6 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.5 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.4 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.7.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.2 (2026-10-01) Esc now closes the palette
- v1.7.1 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.7.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.6.2 (2026-09-26) Renamed the file from `PreferenceManagerForTransformAndAlign.jsx` to `PreferenceManagerForTransformAndAlignPalette.jsx`.
- v1.6.0 (2026-06-27)
