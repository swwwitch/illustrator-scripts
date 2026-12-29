# Unlock objects by clicking them in a schematic

[![Direct](https://img.shields.io/badge/Direct%20Link-UnlockInSchematic.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/UnlockInSchematic.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/UnlockInSchematic.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Shows a schematic of the objects on the active artboard in a dialog.
- Locked objects are marked with a padlock. Click one to unlock just that object.

### Features

- Shows locked objects in orange with a padlock icon
- Click to unlock; click again to undo
- Handles objects locked individually inside groups
- Handles locked layers
- Japanese / English UI

### How to Use

1. Activate the artboard
2. Run the script
3. In the schematic, click the objects (or their padlocks) you want to unlock
4. Click OK

### Notes

- Objects are unlocked when you click OK. Cancel changes nothing.
- Clicking an object on a locked layer unlocks the layer as well, so other objects on that layer become editable unless they are locked individually.
- Objects locked inside a locked group get their padlocks once you unlock the group.
- When objects overlap, click the padlock to pick the right one.
- Hidden objects, hidden layers, guides and objects outside the artboard are not shown.
- Clicking an object that was not locked does nothing.

### Update History

- v1.0.0 (2026-12-30) Initial release
