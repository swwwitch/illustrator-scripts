# Pathfinder operations from a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-AiSmartPathfinderPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/AiSmartPathfinderPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSmartPathfinderPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A persistent palette that applies Pathfinder operations to the selected objects.

Clicking an icon delegates the operation to the main engine and runs it immediately.

### Features

- Two tabs: Basic and Special
- Mode: exclusive radio buttons for the output mode (shortcuts P / C / F)
- Shape mode: Unite, Minus Front, Intersect and Exclude (Adobe Pathfinder commands 0–3)
- Operations run through BridgeTalk on the main engine

### Usage

1. Select the objects you want to combine.
2. Run the script to open the palette.
3. Choose the mode and click the operation icon.

### Notes

- The palette is a `#targetengine` resident script: after editing the code, **close the palette before running it again**, otherwise the old code keeps running.

### Update History

- v1.1.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.13 (2026-12-15) [Clear Effects] now also removes effects applied to several objects with Apply as Effect in this palette (they sit on a temporary group). When some objects cannot be cleared, the number is shown (it used to say Applied). [Force] no longer removes a point where the path doubles back (a point not between its neighbors), which changed the shape. When an operation fails after ungrouping, the palette now asks you to undo. After a timeout, reopening the palette no longer lets the next operation start before the previous one finishes.
- v1.1.12 (2026-12-15) Fixed removing redundant anchor points on straight segments, which failed with an error
- v1.1.11 (2026-12-03) Fixed the script name and version not showing at the bottom left
- v1.1.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.7 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.1.6 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.5 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.1.4 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.3 (2026-09-28) In Japanese, the status shown after applying now uses a full-width colon. Temporary actions on the BridgeTalk side now use the shared part. Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held).
- v1.1.2 (2026-09-26) Renamed the file from `AiSmartPathfinder.jsx` to `AiSmartPathfinderPalette.jsx`.
- v1.1.0
