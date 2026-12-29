# Ungroup nested subgroups recursively

[![Direct](https://img.shields.io/badge/Direct%20Link-SimplifyGroups.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/group/SimplifyGroups.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SimplifyGroups.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Recursively ungroups subgroups inside the selected group.
- The outermost group and any clipping groups inside it remain intact (subgroups inside clipping groups are still ungrouped).
- Other selected objects are moved into the group. With several groups, everything is grouped together first.

### Main Features

- Recursive ungrouping of subgroups
- Moves other selected objects into the group (auto-groups when there are several groups)
- Uses Illustrator's "ungroup" menu command internally

### Process Flow

1. Check document and selection
2. If other objects are selected, move them into the group, or group everything when there are several groups
3. Recursively find and ungroup subgroups

### Notes

- Locked or hidden subgroups are left as they are.
- Opacity, blending mode, effects and graphic styles applied to an ungrouped subgroup are lost.
- With several groups selected, the selected groups are also ungrouped inside the new combined group (clipping groups are kept).

### Change Log

- v1.3.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250707): Initial release
- v1.3.1 (20260922): Reworked the processing; objects can now be moved into clipping groups masked by text; locked or hidden subgroups are now left intact
- v1.3.2 (20261123): Clipping groups inside the selection are now kept, so their masks are not released
- v1.3.3 (20261202): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
