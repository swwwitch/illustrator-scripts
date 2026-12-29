# Wrap each object in its own group

[![Direct](https://img.shields.io/badge/Direct%20Link-GroupEachSelection.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/group/single-function/GroupEachSelection.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/GroupEachSelection.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Wraps each selected object in its own group.
- Instead of one group for the whole selection, you get one group per object.

### Usage

1. Select the target objects
2. Run the script

### Notes

- Each new group is created in the same parent container as its object, and the stacking order is preserved.
- Shows an alert and stops when no document is open or nothing is selected.

### Change Log

- v1.0.5 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.2 (20260927): The new groups are selected afterwards. Alerts are shown in English on English systems. Shows an alert and stops while text is selected with the Type tool
- v1.0.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
