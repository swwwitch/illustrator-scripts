# Split paths evenly into a grid of rows and columns

[![Direct](https://img.shields.io/badge/Direct%20Link-SplitIntoGridTemplate.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/path/SplitIntoGridTemplate.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SplitIntoGridTemplate.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Splits the selected paths evenly into the number of rows and columns you set. You can leave gaps between the pieces and add guides where they are split.

### Main Features

- Splits not only rectangles but also circles, freeform paths and compound paths
- Buttons for common splits (2 to 4 pieces left/right or top/bottom, and 2 × 2)
- Set the row and column gaps (the link icon keeps them equal)
- Creates guides at the edges and centers of the pieces
- Lets you check the result in a preview

### How to Use

1. Select the paths
2. Run the script and set Rows and Columns, or click a Split button
3. Set the gutters and guides if needed and click OK

### Options

The dialog box has the following items.

| Item | What it does |
|---|---|
| Rows / Columns | 1 to 20 each. The default is 1 row and 2 columns |
| Add Gutters | Turn on to set Row Gap and Column Gap |
| Create Guides | Choose from Edges, Vertical Center and Horizontal Center. Option-click switches between all on and only that item on |
| Extension | How far the guides extend beyond the original path |
| Convert to Live Shape | Converts rectangles and similar pieces to live shapes (on by default) |
| Show Center Point | Shows the center point of each piece (on by default) |

### Notes

- The split is based on the rectangle enclosing the path, so the pieces of a circle, for example, do not have equal areas
- Paths inside groups, guides, clipping paths, and locked or hidden paths are skipped
- Paths with neither a fill nor a stroke cannot be split
- The original paths are removed
- Settings are kept until you quit Illustrator

### Update History

- v1.0.11 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.10 (2026-12-09): The stepper buttons are no longer redrawn before the dialog box appears, which could slow down opening it (shared part updated)
- v1.0.9 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.8 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (shared part updated)
- v1.0.7 (2026-11-05): Moved the version from the title bar to the bottom left of the dialog box, small and dimmed (shared part added)
- v1.0.6 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-09-28): Initial version
