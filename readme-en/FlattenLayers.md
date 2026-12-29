# Merge layers

[![Direct](https://img.shields.io/badge/Direct%20Link-FlattenLayers.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/FlattenLayers.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FlattenLayers.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Created

2025-04-14

### Updated

2026-04-15

### Overview

- Show a dialog before execution so the processing conditions can be selected
- Flatten objects from non-excluded layers and sublayers into the specified destination layer
- Let the user choose whether locked / hidden layers and objects are excluded
- Automatically dim UI items when there are no locked layers, hidden layers, hidden objects, guides, or sublayers in the document
- Toggle all exclusion options on / off only for the items that are currently enabled
- Optionally move remaining non-empty sublayers to the top level
- Let the user choose how guides are handled: integrate, keep in the current layer, or move to another layer
- In “Keep in the current layer” mode, guides directly under sublayers are hoisted to the parent layer
- In “Move to another layer” mode, guides are moved to the specified guide layer after flattening
- Delete empty layers / sublayers repeatedly until no more removable empty layers remain
- Apply skipLockedLayers / skipHiddenLayers consistently to both top-level layers and sublayers
- Layers that still contain only guides are not treated as empty
- Let the user specify the destination layer name, reuse an existing destination layer, and set the destination layer color
- If destination-layer reuse is off and the same name already exists, create a new layer with a numbered unique name

### Process Flow

1. Get the active document (exit if none)
2. Show the options dialog, automatically dim irrelevant items, and exit if canceled
3. Reuse the existing destination layer or create a new uniquely named one according to the selected options
4. Flatten items from eligible non-excluded layers and sublayers into the destination layer
5. If the guide mode is “Keep in the current layer,” hoist guides directly under sublayers to the parent layer
6. Optionally move remaining non-empty sublayers to the top level
7. If the guide mode is “Move to another layer,” move guides from the flattened result into the specified guide layer
8. If enabled, repeatedly delete empty layers / sublayers until none remain
9. If any failures occurred, show only the failure counts after processing

### Update History

- v1.7.17 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250414) : Initial release
- v1.7.1 (20260408) : Added automatic dimming of irrelevant exclusion UI, enabled-only toggle-all behavior, consistent skipLockedLayers / skipHiddenLayers handling for sublayers, clearer guides-panel initialization, and updated overview/comments
- v1.7.3 (20260413) : Narrowed excluded layer names to only "bg" (removed "背景" and "background")
- v1.7.4 (20260415) : Added option to move guides from excluded layers to the guide layer (available when "Move to another layer" is selected, default ON)
- v1.7.6 (20260928) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.7 (20260928) : The button row is now built with the shared part
- v1.7.8 (20260929) : Dialog opacity changed to 98%
- v1.7.9 (20260930) : Fixed an error when running with characters selected by the Type tool
- v1.7.10 (2026-10-01) The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.7.11 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.7.12 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.13 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.7.14 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.15 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.16 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

### Script info

- Version: v1.7.12
