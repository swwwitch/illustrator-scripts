# Toggle artboard name and border display

[![Direct](https://img.shields.io/badge/Direct%20Link-PresetManagerArtboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/single-function/PresetManagerArtboard.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PresetManagerArtboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Switches the artboard-name and artboard-border display preferences from a dialog.

### Features

- Preset switching (Default / Emphasis / Light)
- Artboard name display
- Highlight color and stroke width
- A Video Ruler button as a shortcut

### Usage

1. Run the script.
2. Changing any control applies it right away.
3. Click Close to dismiss the dialog.

### Notes

- Every control writes to the preferences the moment you change it; there is no undo.
- On launch, if the current settings match one of the presets, that radio button is selected.
- The highlight color is picked from nine presets; the closest one to the current value is selected initially.

### Update History

- v1.0.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.7 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.0.6 (2026-10-01) Placed the button row directly in the dialog like other scripts and removed the hand-written centering. Unified the window and panel margins and spacing with the shared layout part
- v1.0.5 (2026-09-30) Fixed an error when running with characters selected by the Type tool
- v1.0.4 (2026-09-29) Dialog opacity changed to 98%
- v1.0.3 (2026-09-28) The button row is now built with the shared part
- v1.0.3 (2026-09-28) Removed the space after the colon in English field labels, matching the Japanese labels
- v1.0.2 (2026-09-28) The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.1 (2026-09-19) Merged the palette variant PresetManager-artboards.jsx
- v1.0.0 (2026-03-23)
