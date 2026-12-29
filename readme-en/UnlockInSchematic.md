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
- Japanese / English UI

### How to Use

1. Activate the artboard
2. Run the script
3. In the schematic, click the objects (or their padlocks) you want to lock or unlock
4. Click OK

### Notes

- Changes are applied when you click OK. Cancel changes nothing.
- Clicking an object on a locked layer unlocks the layer as well, so other objects on that layer become editable unless they are locked individually. Clicking it again locks only that object, not the layer.
- Objects locked inside a locked group get their padlocks once you unlock the group.
- When objects overlap, click the padlock to pick the right one.
- Hidden objects, hidden layers, guides and objects outside the artboard are not shown.
- A group is locked as a whole. Objects inside a group cannot be newly locked one by one.

### Update History

- v1.1.0 (2026-12-30) Click an unlocked object to lock it. Fixed text and badges in the schematic being measured at the wrong size, which pushed text off center or out of its frame (shared part updated)
- v1.0.0 (2026-12-30) Initial release
