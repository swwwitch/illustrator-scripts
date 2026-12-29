# Apply the Convert to Shape live effect from a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-LEConvertToShapePalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/single-function/LEConvertToShapePalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LEConvertToShapePalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A persistent palette that applies the "Convert to Shape" live effect to the selection. Pick Rectangle/Ellipse and Absolute/Relative sizing plus width/height (pt); the selection updates as a live preview. All DOM work is delegated to the main engine via BridgeTalk.

### Script info

- Version: v1.1.14

### Update History

- v1.1.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.13 (2026-12-15) The preview no longer uses app.undo(), which could revert edits made in the document; it now works on a duplicate of the selection while the originals are hidden. Apply changes the original objects directly. While a reply is late nothing more is sent, so nothing is applied twice
- v1.1.12 (2026-12-15) Undoing the preview when the palette is closed during a preview is now sent without waiting for a reply; closing could hang or crash Illustrator
- v1.1.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.1.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.7 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.6 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.1.5 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.4 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.1.3 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.2 (2026-10-01) Moved the Apply button from inside the panel to the standard button row at the bottom of the palette. Unified the window and panel margins and spacing with the shared layout part
- v1.1.1 (2026-09-28) Removed the space after the colon in English field labels (shared localization helpers)
- v1.1.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.0.1 (2026-09-26) Renamed the file from `LEConvertToShape.jsx` to `LEConvertToShapePalette.jsx`.
