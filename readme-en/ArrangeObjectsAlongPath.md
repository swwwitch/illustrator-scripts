# Distribute objects evenly along a path

[![Direct](https://img.shields.io/badge/Direct%20Link-ArrangeObjectsAlongPath.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/ArrangeObjectsAlongPath.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArrangeObjectsAlongPath.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Distributes several objects evenly along a single path taken from the selection.

### Features

- The reference path is chosen automatically (largest area), or as the frontmost or backmost object
- The duplicate panel sets how many copies are laid out

### Usage

1. Select the objects to distribute together with the path.
2. Run the script.
3. Choose how the path is picked and how many copies to make, then run it.

### Notes

- "Automatic (largest area)" uses the bounding-box area for open paths.
- The duplicate panel is enabled by default only when exactly two objects are selected, and the count starts at 2.

### Article

[Arrange multiple objects along a path in Illustrator (Japanese)](https://note.com/dtp_tranist/n/ndb2b7e8ec5ca)

### Update History

- v1.6.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.6.13 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.6.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.6.11 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.6.10 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.6.9 (2026-10-31): Fixed an error, instead of an alert, when no document is open or fewer than two objects are selected. Rebuilding the preview could leave the contents of a hidden group selected and arrange those instead; the preview now keeps using the selection from the first preview. Renamed panels and options (Base Path, Choose By, After Arranging, Radial, Rotate 180°, Even, Forward, Randomize All). Count now ends with a colon, and its tooltip gives the actual range (2-20). Added a tooltip to Random order. A non-numeric angle now resets to 0. Updated the stepper part. Edges are hidden while the script runs and restored when it ends
- v1.6.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.6.7 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.6.6 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.6.5 (2026-09-30): Dropped the script's own rightward shift of the dialog on first open
- v1.6.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.6.3 (2026-09-29): Dialog opacity changed to 98%
- v1.6.2 (2026-09-28): The button row is now built with the shared part
- v1.6.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.6.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.5.0 (2026-03-03)
