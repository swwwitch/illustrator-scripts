# Merge pattern fills into regular paths with Pathfinder Merge

[![Direct](https://img.shields.io/badge/Direct%20Link-ExpandPatternByMerge.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/ExpandPatternByMerge.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExpandPatternByMerge.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Expands the fills of the selected objects with Object > Expand, groups them, applies the Pathfinder Merge effect, then expands the appearance. Turns pattern fills and the like into regular paths without a 3D effect.

### Usage

1. Select the objects to expand.
2. Run the script.

No dialog is shown; the script runs right away.

### What it does

1. Runs Object > Expand on the fills only
2. Groups the result and names the group "Expanded Pattern"
3. Applies the Pathfinder Merge effect to the group
4. Runs Object > Expand Appearance

### Choosing between this and ExpandPattern

[ExpandPattern](ExpandPattern.md) also expands pattern fills into regular paths, but by a different method. Choose the one that suits the pattern.

- Patterns that use transparency: use ExpandPattern. With this script, the look of overlapping areas may be lost.
- Artwork with gradients: ExpandPattern turns gradients into images. If you do not want that, try this script.

### Notes

- Object > Expand is run through a temporary action, which is removed afterwards.
- Gradients are expanded into 255 steps (change `EXPAND_GRADIENT_STEPS` near the top of the script).
- Expanded fills cannot be turned back into pattern fills. Duplicate the original objects first if you may need them.

### Update History

- v1.0.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.1 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-10-04) Initial release
