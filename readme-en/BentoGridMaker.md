# Make a bento grid by splitting into cells and merging them

[![Direct](https://img.shields.io/badge/Direct%20Link-BentoGridMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/BentoGridMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/BentoGridMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Splits the area of the selected objects into rows and columns of cells. With nothing selected, it uses the active artboard.
- Drag across cells in the dialog's schematic to merge them into a bento grid of large and small cells.

### Features

- Sets the rows and columns (1 to 12), the row and column gaps, the margins, and the corner radius
- Drag in the schematic to merge cells; click a merged cell to split it
- Option-click to lock cells, then Re-split to divide the remaining area as one shape
- Adds guides along the rows and columns
- Previews the result on the artboard
- Carries the original path's fill, stroke and opacity over to the cells
- Applies round corners as the Round Corners effect, editable later in the Appearance panel
- Remembers the last settings and merges until Illustrator quits
- Japanese / English UI

### How to Use

1. Select the object to split, such as a rectangle (select nothing to split the artboard)
2. Run the script
3. Set the rows, columns, gaps, margins and corner radius
4. Drag across the cells to merge in the schematic
5. Click OK

### Merging and splitting cells

- The range to be merged is shown in blue while you drag. Release the mouse button to merge it.
- If the range covers only part of a merged cell, it grows to include the whole cell.
- Click a merged cell to split it again. Re-split undoes every merge except the locked ones.
- Merges cut off by reducing the rows or columns come back when you restore the count, unless you click Re-split.

### Margins

- Leaves space inside the selected objects or the artboard and builds the grid within it. The margins start at 0.
- Set them with Top, Bottom, Left and Right in the Margins tab. While the link icon is on, all four stay equal.
- The size of the artboard (or the selected objects) and the effective size inside the margins are shown in the Margins tab.
- Locked cells do not move when you change the margins.

### Locking and re-splitting

- Option-click a cell in the schematic to lock it; Option-click again to unlock it. Locked cells are shown in orange with a padlock.
- Locked cells keep their position, size and number of divisions. They cannot be merged or split by dragging or clicking.
- Re-split treats everything outside the locked cells as one shape and splits it by the Rows and Columns values. Merges in that area are discarded.
- While cells are locked, changing Rows or Columns re-splits only the remaining area, even without clicking Re-split.
- If the remaining area is not a rectangle (an L shape, for example), its bounding rectangle is split and the parts that run into locked cells are trimmed off.
- An unlocked cell becomes part of the remaining area the next time it is split.
- Locks are not remembered. The dialog always opens with nothing locked.

### Options

| Item | Description |
| --- | --- |
| Round Corners | When on, rounds the corners of the cells by the given radius with the Round Corners effect. The paths themselves stay square. When off, the corners are square (the radius value is kept). |
| Round Locked Cells | Turns round corners on or off separately for the locked cells. The radius is shared with Round Corners. Available only while cells are locked; it starts with the same setting as Round Corners when you lock the first cell. |
| Keep Original Objects | When off, the original objects are deleted and replaced with the cells. Off by default when only paths are selected; on when the selection includes images, text or groups. |
| Add Guides | When on, draws guides along the edges of the rows and columns (both sides of each gap) and around the locked cells. The guides stay even where cells are merged. Off by default. |
| Extension | How far the guides extend beyond the artboard or the selected objects. At 0, they run from edge to edge. |

### Notes

- When the artboard is used, the cells are created in 20% gray at the front of the active layer. The script cannot run if that layer is locked or hidden.
- Circles and other shapes are split by their bounding rectangle. The cells are not clipped to the original shape.
- When several objects are selected, the area around all of them becomes one grid.
- The contents of images and text are not split. The cells are created in front of the originals.
- The fill and stroke come from the frontmost selected path. Without a path, the cells are filled with 20% gray. Effects and additional fills or strokes are not carried over.

### Article

[Split into rows and columns and merge cells by dragging to make a bento grid with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/n9508b2d67748)

### Update History

- v1.4.1 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.0 (2026-12-29) Added Margins for the four sides, and Add Guides with an extension. The active artboard is now used when nothing is selected. Added a link icon to Rows and Columns to keep the two numbers equal
- v1.3.0 (2026-12-28) Added Round Locked Cells to turn round corners on or off separately for the locked cells. Round corners are now applied as the Round Corners effect
- v1.2.0 (2026-12-28) Added cell locking (Option-click) and Re-split, which divides the remaining area as one shape and replaces Split All
- v1.1.0 (2026-12-28) Added a checkbox to turn round corners on and off
- v1.0.0 (2026-12-28) Initial version
