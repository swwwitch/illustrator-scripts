# Add artboards that follow the existing layout

[![Direct](https://img.shields.io/badge/Direct%20Link-AddArtboardPlus.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/AddArtboardPlus.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddArtboardPlus.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Analyzes how the existing artboards are arranged in rows and columns and inserts new ones that follow the same pattern.

### Features

- Method: empty artboard, or duplicate of the current one (default from `DEFAULT_ADD_METHOD`)
- Position: after the current artboard (default), or at the end. Direction is right (horizontal) or down (vertical)
- Count: available only for empty artboards
- Spacing: estimated from the existing layout and shown in ruler units

### Usage

1. Make the reference artboard active.
2. Run the script.
3. Choose the method, position, count and spacing, then run it.

### Notes

- When the direction differs from the existing layout, new artboards go directly below, or right next to, the base artboard (current or last). With After Current Artboard, if the spot is taken, the artboards beyond it move over together with their artwork

### Update History

- v1.3.0 (2027-01-02) Insert Position now starts with After Current Artboard for blank artboards too (switching the method no longer changes it). When adding in a direction other than the existing layout's and the spot is taken, the artboards beyond it now move over so that the new one goes directly below (or right next to) the current artboard. Fixed new artboards still overlapping existing ones when sizes or gaps are mixed
- v1.2.15 (2027-01-02) Fixed new artboards overlapping existing ones when sizes or gaps are mixed. When the result does not fit on the canvas, the script now says so without moving anything. Fixed the start of the second and later rows shifting when the spacing is changed with "Apply to Added Only". When adding in a direction other than the existing layout's and the spot is taken, the new artboard now moves on to the next free spot. Fixed objects that straddle a shared edge being moved twice when the spacing is 0. Direction now starts with the existing layout's direction. Positions no longer shift when the coordinate system is left set to the artboard
- v1.2.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.1
- v1.1.2 (20260914) : Fixed the layout direction or column count being misdetected from tiny coordinate differences, artboards being placed using the rounded display value when the spacing was left unchanged, and the gap after inserted artboards keeping the old spacing in "Added artboards only" mode, and values being rounded on keys other than Up/Down. Negative spacing is now treated as 0
- v1.1.3 (20260914) : Revised the UI wording (spacing scope is now "Apply to Added Only / Apply to All", and the alerts are more specific), added tooltips that explain each option and its shortcut key, and split the internal functions by role
- v1.2.0 (20260927) : Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.2.1 (20260928) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.2 (20260928) : The button row is now built with the shared part
- v1.2.2 (20260928) : Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.2.3 (20260929) : Dialog opacity changed to 98%
- v1.2.4 (20260930) : Fixed an error when running with characters selected by the Type tool
- v1.2.5 (2026-10-01) The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.2.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.2.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.8 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.2.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.12 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.2.13 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)

