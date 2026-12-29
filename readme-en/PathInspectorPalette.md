# Show path statistics in a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-PathInspectorPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/single-function/PathInspectorPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PathInspectorPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Count path stats for the selection / whole document and show them in a persistent palette
- Export the stats as a plain text report
- Persistent palette: keep it open, change selection, press Refresh to recount
- Delegate DOM counting to the main engine via BridgeTalk

### Main Features

- Path stats: open/closed, anchor points, handles, compound paths, compound shapes
  * Guide paths (guides=true) are excluded from path stats
- Recursively count paths inside groups
- Export button writes a plain text report to the desktop
- Remember and restore the palette position during the current session

### Process Flow

- Show a persistent palette (existing one is closed first to prevent duplicates)
- On Refresh (or right after showing), delegate counting to the main engine
- Parse the marker-based result and update the path panel
- Export is generated from the collected data

### Script info

- Version: v1.0.13
- First release: 20260731
- Last updated: 2026-10-10

### Update History

- v1.0.13 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.12 (2026-12-15) Export no longer overwrites a file with the same name; it adds a serial number. Waits longer for a reply in large documents, and does not resend right after a timeout (counts piled up and froze Illustrator for a long time). Fixed an error when counting while editing text (it now counts the whole document as with no selection)
- v1.0.11 (2026-12-15) Fixed paths inside compound paths being counted twice in the whole-document totals. Closing no longer redraws the document, which could crash Illustrator
- v1.0.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.7 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.0.6 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.5 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.0.4 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.0.3 (2026-09-28) Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held).
- v1.0.3 (2026-09-28) In Japanese, the status-line error text now uses a full-width colon.
- v1.0.2 (2026-09-26) Renamed the file from `PathInspector.jsx` to `PathInspectorPalette.jsx`.
