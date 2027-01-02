# Hide artboard edges for an "infinite canvas" view

[![Direct](https://img.shields.io/badge/Direct%20Link-InfiniteArtboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/InfiniteArtboard.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/InfiniteArtboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Hides the artboards and guides and sets the canvas color to white, so the window looks like one endless sheet of paper. Use it to sketch out ideas without thinking about artboards.

### Main Features

- Hides Trim View, artboards, guides and the video rulers in one go
- Sets the canvas color to white
- Leaves items that are already hidden as they are

### How to Use

1. Set up the helper app (first time only; see Notes below)
2. Open a document and run the script (no dialog box appears)

### Notes

- The menus are switched by the helper app `/Applications/SetAiMenuState.app`. Its source is `helpers/SetAiMenuState.applescript` in ai-scripts; build it with `osacompile -o /Applications/SetAiMenuState.app helpers/SetAiMenuState.applescript`
- The helper app needs permission under System Settings > Privacy & Security > Accessibility
- Without the helper app, only the canvas color changes
- The menus switch right after the script ends
- The script cannot restore the original view. Use the View menu or [ViewToggles](ViewToggles.md)
- The English menu names have not been verified
- macOS only

### Update History

- v1.0.2 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.1 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.0 (2026-10-09): Initial version
