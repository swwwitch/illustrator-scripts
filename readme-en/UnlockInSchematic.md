# Lock and unlock objects by clicking them in a schematic

[![Direct](https://img.shields.io/badge/Direct%20Link-UnlockInSchematic.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/UnlockInSchematic.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/UnlockInSchematic.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Shows a schematic of the objects on the active artboard in a dialog.
- Locked objects are marked with a padlock. Click any object to switch it between locked and unlocked.

### Features

- Shows locked objects in orange with a padlock icon
- Click to lock or unlock
- Handles objects locked individually inside groups
- Handles locked layers
- Excludes objects that cover most of the artboard, such as backgrounds
- Excludes the layers you choose
- Unlocks everything on the active artboard
- Japanese / English UI

### How to Use

1. Activate the artboard
2. Run the script
3. In the schematic, click the objects (or their padlocks) you want to lock or unlock
4. Click OK

### Options

| Item | Description |
| --- | --- |
| Show Locked Objects Only | When on, unlocked objects are not shown in the schematic. Those you unlock in the dialog stay visible so you can undo it. Off by default. Remembered until Illustrator quits. |
| Excluded Objects: Artboard Coverage | When on, objects covering at least this share of the artboard are not shown and cannot be clicked, so you do not lock or unlock a background by mistake. On at 90% by default. Remembered until Illustrator quits. |
| Excluded Layers | Lists the top-level layers. Turn on a checkbox to hide the objects on that layer (sublayers included) and keep them from being clicked. Layer names are remembered until Illustrator quits, so layers with the same names start out on next time. |
| Layer padlock | Shows whether the layer is locked. Click it to lock or unlock the layer, even when the layer is excluded. |
| Unlock All | Unlocks every object on the active artboard, including objects locked inside groups and locked layers. Excluded layers and objects left out by Artboard Coverage are not changed. Applied when you click OK. |

### Notes

- Coverage is the area of the object's bounding box that overlaps the artboard. A group is measured as a whole, and excluding it hides the objects inside as well.
- Excluded Layers lists only the layers with objects on the active artboard. The list is not shown when there is just one, and scrolls when there are six or more.
- If you exclude an object after changing its lock, the change is still applied when you click OK.
- The Locked objects count leaves out excluded objects. To unlock a background, turn the exclusion off.

- Changes are applied when you click OK. Cancel changes nothing.
- Clicking an object on a locked layer unlocks the layer as well, so other objects on that layer become editable unless they are locked individually. Clicking it again locks only that object, not the layer.
- Objects locked inside a locked group get their padlocks once you unlock the group.
- When objects overlap, click the padlock to pick the right one.
- Hidden objects, hidden layers, guides and objects outside the artboard are not shown.
- A group is locked as a whole. Objects inside a group cannot be newly locked one by one.

### Update History

- v1.4.1 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.0 (2026-12-30) Added the Unlock All button and Show Locked Objects Only. Split the exclusion settings into two side-by-side panels, Excluded Objects and Excluded Layers, and moved the locked object count above the schematic, centered
- v1.3.0 (2026-12-30) Added Excluded layers to leave the layers you choose out of the schematic, and to lock or unlock layers
- v1.2.0 (2026-12-30) Objects covering most of the artboard can be excluded (90% or more by default)
- v1.1.0 (2026-12-30) Click an unlocked object to lock it. Fixed text and badges in the schematic being measured at the wrong size, which pushed text off center or out of its frame (shared part updated)
- v1.0.0 (2026-12-30) Initial release
