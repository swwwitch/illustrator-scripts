# Create, detach and adjust type on a path

[![Direct](https://img.shields.io/badge/Direct%20Link-PathTextToolkit.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/PathTextToolkit.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PathTextToolkit.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A toolkit that creates, detaches and adjusts point type and type on a path.

- Attach to a path: place the text along the selected path (or along the path of existing type on a path)
- Generate an arch: build an arch path from the text automatically and create type on a path
- Generate a circle: build a circular path from the text width automatically and create type on a path
- Detach text: split type on a path into its text and its path (with options to keep or drop the formatting, and to delete the path)

### Update history

- v1.4.14 (2026-12-30) Fixed the preview staying and the original text remaining hidden after closing with Esc, arches shifting vertically depending on the position on the artboard, paths selected with the text being deleted even when the conversion failed, paths inside groups being deleted as well (only directly selected paths are removed now), temporary copies left behind when measuring failed, and the tracking field not accepting a leading "-"
- v1.4.13 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.0 (20260927) : Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.4.1 (20260928) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.2 (20260928) : The button row is now built with the shared part
- v1.4.3 (20260929) : Dialog opacity changed to 98%
- v1.4.4 (20260930) : Fixed an error when running with characters selected by the Type tool
- v1.4.5 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.4.6 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.4.7 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.4.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.4.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.12 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

### Script info

- Version: v1.4.8
