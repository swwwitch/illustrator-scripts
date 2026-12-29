# Keep only the active artboard

[![Direct](https://img.shields.io/badge/Direct%20Link-KeepActiveArtboardOnly.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/KeepActiveArtboardOnly.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/KeepActiveArtboardOnly.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Keeps only the active artboard, or removes every empty artboard in one pass.

### Features

- Removes every artboard but the active one, along with the objects and object guides outside it (turn the option off to remove the artboards only)
- Temporarily relaxes locked, hidden and template layers and groups, then restores them afterwards
- Guides are tested against the path itself, not just the bounding box
- Removes empty artboards together, with a toggle for whether hidden layers and objects count as occupying an artboard
- The target count updates as soon as the toggle changes
- Japanese / English UI

### Usage

1. Make the artboard you want to keep active.
2. Run the script.
3. Pick which artboards to remove, check the options and click OK.

### Notes

- The changes cannot be undone, so duplicating the file before running it is recommended.
- Ruler guides are never removed.
- Visibility is resolved through the ancestors, so hidden items inside groups, and items under hidden groups or layers, are treated the same way.
- "Empty artboards" is unavailable when the document has only one artboard.

### Update History

- v1.2.15 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.2.14 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.13 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.12 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.11 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.2.10 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.9 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.2.8 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.2.7 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.2.6: Button rows with only right-side buttons are now centered
- v1.2.5: Fixed an error when running with characters selected by the Type tool
- v1.2.4: Dialog opacity changed to 98%
- v1.2.3: The button row is now built with the shared part
- v1.2.2: The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.1: Absorbed RemoveOtherArtboards.jsx and RemoveEmptyArtboards.jsx; the artboards to remove are now chosen in a dialog
- v1.2: Initial version
