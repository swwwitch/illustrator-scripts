# Swap or reorder objects by dragging shapes in a schematic

[![Direct](https://img.shields.io/badge/Direct%20Link-SelectionSchematic.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/SelectionSchematic.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SelectionSchematic.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Draws the shapes, relative positions and stacking order of the selected objects as a schematic in a dialog.
- Drag and drop a shape in the schematic to move the actual objects on the artboard. You can swap just two objects or change the order.

### Features

- Swaps just two objects, or changes the order
- Detects whether the objects form a row, a column or a grid
- Keeps either the gaps or a reference point (nine points, such as the center or top left)
- Can use the visible size, including strokes and effects
- Numbers the shapes in their original order
- Marks groups with an orange dashed frame and a light tint
- Reverse flips the whole order at once
- Shows the resulting order in the schematic while you drag, with a green frame where the shape will land and a green outline on the shape it swaps with
- Reset puts everything back and keeps the dialog open (Cancel puts everything back and closes it)
- Remembers the previous settings
- Japanese / English UI

### Usage

1. Select two or more objects
2. Run the script
3. Drag a shape in the schematic onto the one to swap it with (repeat as often as you like)
4. Change On Drop and Position Reference if needed
5. Click OK

### On Drop panel

| Item | Description |
| --- | --- |
| Swap Two | Drop a shape onto another to swap just those two. The other objects stay where they are. This is the default. |
| Reorder | Inserts the shape where you drop it, and the shapes in between shift along. |

With Reorder, the insertion point depends on the arrangement.

- In a row or a column, the order changes when the dragged shape passes the center of another shape.
- A grid is ordered from the top left to the right, then on to the next row. The dragged shape goes to the nearest position in the grid.

### Position Reference panel

| Item | Description |
| --- | --- |
| Keep Gaps | Keeps the outer edges and the gaps between neighbors. With Swap Two, the outer edges of the two are kept, so the gaps to objects between them change when the two differ in size. The default for a row or a column; not available for a grid. |
| Keep Reference Point | Keeps the position of the point chosen on the right (center, top left, etc.). Gaps change when sizes differ. For a grid, the point that matches the existing alignment is selected at first. |
| Use Visible Size (Including Strokes and Effects) | When off, path sizes without strokes and effects are used. |

- Changing these after moving objects recalculates all the positions and keeps the current order.
- In a row or a column, Keep Reference Point also exchanges the positions across the direction of the row or column.

### Variables

Change these in the User Settings block at the top of the script.

| Variable | Default | Description |
| --- | --- | --- |
| `DEFAULT_DROP_MODE` | `"swap"` | Initial choice in On Drop; later runs start with the previous settings (`"swap"` = Swap Two, `"reorder"` = Reorder) |
| `CURVE_DIVISIONS` | `12` | Number of straight segments per curve in the schematic |
| `MAX_DETAILED_ITEMS` | `500` | Maximum number of objects drawn in detail; the rest are drawn as rectangles |
| `DRAG_THRESHOLD` | `3` | Movement that counts as a drag (px) |
| `HIT_TOLERANCE` | `3` | Extra clickable area that makes thin lines easier to grab (px) |

### Notes

- A group moves as one object. In the schematic, you can also drag it by the space inside its frame. A clip group is drawn and measured by its mask.
- Only positions change; the stacking order stays the same.
- The numbers show the original order (left to right, top to bottom). Shapes drawn smaller than the number have none.
- Settings are saved to `illustrator-scripts/SelectionSchematic.json` in `Folder.userData` when you click OK. For a grid the reference point is not remembered; it starts from the point that matches the existing alignment.
- With a single object selected, the script only shows the schematic.
- Shows an alert and stops when no document is open or nothing is selected.

### Update History

- v1.4.1 (2026-12-27) The drop position is highlighted in green while you drag
- v1.4.0 (2026-12-27) Added shape numbers, group frames and the Reverse button; the dialog now opens with the previous settings
- v1.3.1 (2026-12-27) Added the Reset button
- v1.3.0 (2026-12-27) Added the On Drop panel (Swap Two / Reorder) and the Position Reference panel (Keep Gaps / Keep Reference Point / Use Visible Size)
- v1.2.0 (2026-12-27) Added support for grids
- v1.1.0 (2026-12-27) Shapes can be dragged and dropped to reorder the objects
- v1.0.0 (2026-12-27) Initial version
