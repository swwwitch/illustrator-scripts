# Fill every area bounded by guides with a rectangle

[![Direct](https://img.shields.io/badge/Direct%20Link-MakeRectangleFromGuides.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/MakeRectangleFromGuides.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/MakeRectangleFromGuides.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Fills every area bounded by vertical and horizontal guide intersections with a generated rectangle. A dialog selects which guides to use and where the rectangles go.

<img alt="The Make Rectangle from Guides dialog" src="../png/ss-1126-896-144-20260817-124427.png" width="50%" />

### Dialog

#### Source Guides

**Guide Type**

| Option | Description |
| --- | --- |
| All Guides | Uses every path marked as a guide (default) |
| Ruler Guides Only | Uses only the guides that run past the artboard edges |

**Layers**

| Option | Description |
| --- | --- |
| All Layers | Looks for guides across the whole document (default) |
| Current Layer Only | Looks only inside the active layer |

**Filters**

| Option | Description |
| --- | --- |
| Current Artboard Only | Uses only the guides that fall inside the current artboard (default: off) |
| Include Locked Layers | Temporarily unlocks locked layers to collect their guides, then restores the lock (default: on) |

#### Rectangles to Create

**Destination**

| Option | Description |
| --- | --- |
| Current Layer | Draws into the active layer (default). Stops if that layer is locked or hidden |
| Specific Layer | Draws into the layer named in the field. An existing layer with the same name is reused; otherwise it is created. Default name is `Generated Rectangles` |

**After Creation**

| Option | Description |
| --- | --- |
| Merge Into a Single Path | Unites every generated rectangle into a single path (default: off) |
| Convert to Shape | Converts the result into live shapes (default: on). When merging, the conversion runs after the merge |

The top of each panel reports how many guides matched (left) and how many rectangles will be created (right). Both refresh as the settings change, so the result can be checked before pressing OK.

### Process Flow

1. Collect the guides that match the settings (temporarily unlocking layers if needed)
2. Classify them as vertical or horizontal and collapse overlapping coordinates
3. Prepare the destination layer
4. Create one rectangle per bounded area
5. Merge and/or convert to live shapes if requested

### Notes

- Rectangles are filled with black in RGB documents and K100 otherwise, at 50% opacity.
- Locked sublayers are not covered by the temporary unlock.
- With "All Guides", a path such as a rectangle turned into a guide contributes only one of its edges.
- "Merge Into a Single Path" unites everything that is selected, so rectangles that are not touching also end up in one path.
- Fill color, opacity, and the default layer name can be changed in the "User settings" block at the top of the script.

### Article

https://note.com/dtp_tranist/n/n4907511336ad

### Update History

- v1.2.11 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.2.10 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.2.9 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.8 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.2.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.2.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.2.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.2.3 (20260929): Dialog opacity changed to 98%
- v1.2.2 (20260928): The button row is now built with the shared part
- v1.2.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.0 (20260817): Added Layers, Current Artboard Only, the Specific Layer destination, and Convert to Shape. The dialog now reports the guide and rectangle counts. Overlapping guides no longer produce zero-size rectangles
- v1.0 (20250713): Initial version

### Script info

- Version: v1.2.7
