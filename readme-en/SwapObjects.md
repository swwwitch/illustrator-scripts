# Swap two selected objects

[![Direct](https://img.shields.io/badge/Direct%20Link-SwapObjects.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SwapObjects.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwapObjects.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script to swap the positions of two selected objects in Illustrator.
- Even when the objects have different widths, the outer left and right edges of the pair can be kept in place.
- The reference can be switched with live preview, and Cancel restores the original positions.

### Main Features

- Two position references
  - **Swap Center Positions**: the objects exchange their center points (the outer edges shift when widths differ)
  - **Swap Keeping Outer Edges**: the outer left and right edges stay fixed, so the total span is unchanged
- Switchable size reference
  - Off: path geometry (geometric bounds)
  - On: appearance including strokes and effects (visible bounds)
- Live preview (Cancel restores the original positions)
- Defaults to "Swap Center Positions" for equal widths, "Swap Keeping Outer Edges" otherwise
- Automatic Japanese / English UI, with tooltips on every option

### Workflow

1. Validate that exactly two swappable objects are selected (locked or hidden items are excluded)
2. Choose the position and size references in the dialog
3. Snapshot the original positions and bounds, calculate the offsets, and apply them
4. Commit with OK, or restore the original positions with Cancel

### Not Supported

- Selections other than exactly two objects
- Objects that cannot be moved or whose bounds cannot be read
- Locked or hidden objects, including those inside a locked or hidden layer or group

### note

https://note.com/dtp_tranist/n/na534a676fae2

### Update History

- v1.3.12 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.2.1 (20260406): Public release
- v1.3.0 (20260721): Fixed "Swap Keeping Outer Edges" doing nothing, refactored the whole script (IIFE, shared layout helpers, categorized labels), added tooltips and a no-document check
- v1.3.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.3 (20260928): The button row is now built with the shared part
- v1.3.4 (20260929): Dialog opacity changed to 98%
- v1.3.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.3.6 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.3.7 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.3.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

