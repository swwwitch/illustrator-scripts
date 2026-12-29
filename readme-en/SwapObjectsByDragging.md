# Swap or reorder objects by dragging shapes in a schematic

[![Direct](https://img.shields.io/badge/Direct%20Link-SwapObjectsByDragging.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/SwapObjectsByDragging.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwapObjectsByDragging.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Draws the shapes, relative positions and stacking order of the selected objects as a schematic in a dialog.
- Drag and drop a shape in the schematic to move the actual objects on the artboard. You can swap just two objects or change the order.

### Features

- With just two objects selected, swaps them as the dialog opens, with no dragging
- Swaps just two objects, or changes the order
- Detects whether the objects form a row, a column or a grid
- Swaps whole rows or columns of a grid
- Swaps only the text, keeping positions and formatting
- Swaps only the appearance (fill, stroke, effects, etc.), keeping positions and text
- Swaps only the contents of clip groups, keeping the masks
- Scales objects proportionally to fit the size of the one they replace
- Swaps the stacking order along with the positions
- Pins objects that should not move (Option-click)
- Undoes and redoes one step at a time (Cmd+Z, Cmd+Shift+Z)
- Keeps either the gaps or a reference point (nine points, such as the center or top left)
- Can use the visible size, including strokes and effects
- Numbers the shapes in their original order
- Marks groups with an orange dashed frame and a light tint
- Shows the resulting order in the schematic while you drag, with a green frame where the shape will land and a green outline on the shape it swaps with
- Marks the actual object with a red frame on the artboard while you drag its shape, then fades the frame out at the new position over 0.6 seconds after the drop
- Buttons that change the whole order at once (Cycle, Reverse and Transpose)
- Reset puts everything back and keeps the dialog open
- Remembers the previous settings
- Japanese / English UI

### Usage

1. Select two or more objects
2. Run the script
3. Drag a shape in the schematic onto the one to swap it with (repeat as often as you like)
4. Change On Drop and Position Reference if needed, or use Cycle and Reverse to change the whole order
5. Click OK

### With just two objects selected

The dialog opens with the two already swapped, so no dragging is needed. If the result is what you want, just click OK.

- The settings from the last time you clicked OK are used. Changing On Drop or Position Reference redoes the swap with the new setting.
- If the last setting was Swap Text Only but the text cannot be swapped (for example, one of them has no text), the positions are swapped instead.
- Reset goes back to the state before the swap. Cancel closes the dialog without swapping.

### Auto Group panel

Choose whether to move whole rows or columns. Available only for a grid.

| Item | Key | Description |
| --- | --- | --- |
| None | N | Moves the objects one by one. This is the default. |
| Rows (Horizontal) | R | Treats each row as one group and moves whole rows up and down. |
| Columns (Vertical) | C | Treats each column as one group and moves whole columns left and right. |

- Each row or column is framed in gray (K60), both in the schematic and on the artboard. In the schematic you can also drag it by the empty space inside the frame.
- Cycle and Reverse also work on whole rows or columns. Transpose always exchanges the rows and columns of the whole grid.
- You can switch at any time. The objects stay where you moved them; only the grouping changes.
- The objects on the artboard are not actually grouped.

### On Drop panel

| Item | Description |
| --- | --- |
| Swap Two | Drop a shape onto another to swap just those two. The other objects stay where they are. This is the default. |
| Reorder | Inserts the shape where you drop it, and the shapes in between shift along. |
| Swap Text Only | Drop a shape onto another to swap only their text; positions and formatting stay. Not available when there is no text to swap. |
| Swap Appearance Only | Drop a shape onto another to swap fill, stroke, effects, opacity, etc.; positions and text stay. Not available when no two objects can be swapped this way. |
| Swap Clipped Contents Only | Drop a shape onto another to swap only the contents of their clip groups; the masks stay as they are. Not available when no two objects can be swapped this way. |

With Reorder, the insertion point depends on the arrangement.

- In a row or a column, the order changes when the dragged shape passes the center of another shape.
- A grid is ordered from the top left to the right, then on to the next row. The dragged shape goes to the nearest position in the grid.

Swap Text Only works as follows.

- It works between text objects, or between groups with the same number of text objects. Text inside groups is matched by stacking order.
- With Rows (Horizontal) or Columns (Vertical) selected, the text of whole rows or columns is swapped.
- Mixed formatting within a text object is unified to that of its first character. Reset and Cancel bring back the original formatting.
- Threaded text and locked text are not included.
- Cycle, Reverse and Transpose still move the objects while this item is selected.

Swap Appearance Only works as follows.

- It works between paths (including compound paths), or between text objects. Groups, images, clip groups and threaded text are not included.
- For text, the fill and stroke colors, stroke weight, effects, etc. are swapped. The font, size, leading, etc. stay. Mixed colors are unified to that of the first character.
- The whole appearance, including effects and multiple fills, is swapped by way of temporary graphic styles. If these cannot be created, only the fill, stroke, opacity and blending mode are swapped.

Swap Clipped Contents Only works as follows.

- It works between clip groups, or between groups with the same number of clip groups, which are paired in stacking order.
- Contents are placed by matching the centers of the masks. When the masks differ in size, the contents are scaled proportionally so that no gaps appear (regardless of Fit to the Other's Size).
- Sizes are always calculated from the original contents, so repeated swaps do not make them grow.
- Clip groups whose contents include hidden or locked objects, and objects containing threaded text, are not included.
- The schematic shows only the shape of the mask, so it does not change. Check the result on the artboard.

### Position Reference panel

| Item | Description |
| --- | --- |
| Keep Gaps | Keeps the outer edges and the gaps between neighbors. With Swap Two, the outer edges of the two are kept, so the gaps to objects between them change when the two differ in size. The default for a row or a column; not available for a grid. |
| Keep Reference Point | Keeps the position of the point chosen on the right (center, top left, etc.). Gaps change when sizes differ. For a grid, the point that matches the existing alignment is selected at first. |
| Use Visible Size (Including Strokes and Effects) | When off, path sizes without strokes and effects are used. |

- Changing these after moving objects recalculates all the positions and keeps the current order.
- In a row or a column, Keep Reference Point also exchanges the positions across the direction of the row or column.

### Order panel

| Button | Description |
| --- | --- |
| Cycle | Moves the first object to the end and the others one place forward. Clicking as many times as there are objects brings back the original order. Available for three or more objects (with two, it would do the same as Reverse). |
| Cycle (Option-click) | Cycles the other way: the last object goes first and the others move one place back. |
| Reverse | Reverses the whole current order. |
| Transpose | Exchanges rows and columns: the first row becomes the first column, and a 2 × 3 grid becomes 3 × 2. Available only for a grid. |

- A grid is ordered from left to right, then on to the next row, so the first object of the second row moves to the end of the first row.
- Transpose keeps the top left position and the horizontal and vertical gaps. Row heights and column widths change to fit the new layout.

### Options panel

| Item | Description |
| --- | --- |
| Fit to the Other's Size | Scales each object proportionally to fit within the size of the one it replaces. Off by default. |
| Swap Stacking Order Too | Swaps the front-to-back order along with the positions. Off by default. |

- Switching either one redoes all your steps from the start with the new setting.
- Both work with Swap Two, Reorder, Cycle and Reverse, but not when moving whole rows or columns, or with Transpose.
- Sizes are compared without strokes and effects. The object is centered where the other one was with Keep Gaps, or aligned to the chosen point with Keep Reference Point.
- The scale is always worked out from the original object, so repeated swaps never shrink it.
- Whether strokes scale follows the Scale Strokes & Effects preference in Illustrator.
- The stacking order is swapped only within the same layer or group. Between different layers, only the positions are swapped.

### Pinning

Option-click a shape in the schematic to pin it in place. Option-click again to release it.

- A pinned shape has a lock mark and a gray outline.
- It cannot be dragged or swapped with. Reorder, Cycle and Reverse skip it and move only the others.
- When the order changes with Keep Gaps, the center positions are kept instead of the gaps.
- With Rows (Horizontal) or Columns (Vertical) selected, the whole row or column is pinned.
- Transpose is not available while anything is pinned.
- Pinned shapes also go back when you undo steps made before pinning, or click Reset.

### Undo and redo

| Key | Description |
| --- | --- |
| Cmd+Z (or Z) | Undoes the last step. Press again to go further back. |
| Cmd+Shift+Z (or Shift+Z) | Redoes one undone step. |

- This covers drops, Cycle, Reverse and Transpose. Changes to the settings and pins are not undone.
- After Reset, you can still redo the steps one by one.

### Buttons

| Button | Description |
| --- | --- |
| Reset | Puts everything back to its original state. The dialog stays open and the settings do not change. |
| Gear icon | Opens Settings. |
| Cancel | Puts everything back and closes the dialog. |

### Settings

Click the gear icon at the bottom left of the dialog to change what is shown on the artboard.

| Panel | Item | Description |
| --- | --- | --- |
| Red Frame | Show a Red Frame on the Dragged Object | When off, no frame is shown. On by default. |
| Red Frame | Remove After Drop | 0 to 10 seconds; the default is 0.6. The frame starts fading at the drop and fades over this whole time. With 0, the frame disappears as soon as you drop the shape. |
| Selection Display | Hide Selection Edges While Running | When on, the edges of the selected objects (paths and anchor points) are hidden while the script runs. On by default. |
| Selection Display | Hide Bounding Box While Running | When on, the box and handles around the selection are hidden while the script runs. On by default. |

- These are saved when you click OK in Settings, and stay even if you then cancel the schematic dialog.

### Variables

Change these in the User Settings block at the top of the script (variables starting with `SCHEMATIC_` are at the top of the reusable schematic block).

| Variable | Default | Description |
| --- | --- | --- |
| `DEFAULT_DROP_MODE` | `"swap"` | Initial choice in On Drop; later runs start with the previous settings (`"swap"` = Swap Two, `"reorder"` = Reorder, `"text"` = Swap Text Only, `"look"` = Swap Appearance Only, `"clip"` = Swap Clipped Contents Only) |
| `DEFAULT_FITS_FRAME` | `false` | Initial state of Fit to the Other's Size; later runs start with the previous settings |
| `DEFAULT_SWAPS_DEPTH` | `false` | Initial state of Swap Stacking Order Too; later runs start with the previous settings |
| `SCHEMATIC_CURVE_DIVISIONS` | `12` | Number of straight segments per curve in the schematic |
| `SCHEMATIC_MAX_DETAILED_ITEMS` | `500` | Maximum number of objects drawn in detail; the rest are drawn as rectangles |
| `DRAG_THRESHOLD` | `3` | Movement that counts as a drag (px) |
| `SCHEMATIC_HIT_TOLERANCE` | `3` | Extra clickable area that makes thin lines easier to grab (px) |
| `TARGET_FRAME_RGB`, `TARGET_FRAME_CMYK` | Red | Color of the frame on the artboard |
| `TARGET_FRAME_STROKE_WIDTH` | `10` | Stroke width of the frame (pt) |
| `TARGET_FRAME_OPACITY` | `50` | Opacity of the frame (%) |
| `LINE_FRAME_RGB`, `LINE_FRAME_CMYK` | K60 | Color of the row and column frames on the artboard |
| `LINE_FRAME_STROKE_WIDTH` | `6` | Stroke width of the row and column frames (pt) |
| `LINE_FRAME_OPACITY` | `30` | Opacity of the row and column frames (%) |
| `DEFAULT_HIDES_EDGES` | `true` | Initial state of Hide Selection Edges While Running; later runs start with the previous settings |
| `DEFAULT_HIDES_BOUNDING_BOX` | `true` | Initial state of Hide Bounding Box While Running; later runs start with the previous settings |
| `DEFAULT_SHOWS_FRAME` | `true` | Initial state of Show a Red Frame on the Dragged Object; later runs start with the previous settings |
| `DEFAULT_FRAME_HOLD_SECONDS` | `0.6` | Initial value of Remove After Drop (seconds); later runs start with the previous settings |
| `FRAME_FADE_INTERVAL` | `40` | Interval between fade steps (milliseconds) |

### Notes

- A group moves as one object. In the schematic, you can also drag it by the space inside its frame. A clip group is drawn and measured by its mask.
- By default only positions change. Sizes and the stacking order change only when you turn them on in Options.
- The numbers show the original order (left to right, top to bottom). Shapes drawn smaller than the number have none.
- Auto Group is not remembered; it always starts with None.
- Everything except the items in Settings is saved to `illustrator-scripts/SwapObjectsByDragging.json` in `Folder.userData` when you click OK. For a grid the reference point is not remembered; it starts from the point that matches the existing alignment.
- The red frame is drawn on a temporary top layer, "SwapObjectsByDragging Preview". The layer is removed 0.6 seconds after the drop (change it in Settings); the dialog does not respond until then. The gray row and column frames are on the same layer and disappear when you go back to None or close the dialog.
- The selection edges are restored when the script ends. If Hide Edges was already on, they would show only while it runs, so turn off Hide Selection Edges While Running in Settings.
- The bounding box is also restored when the script ends. If it was already hidden, it stays hidden.
- With a single object selected, the script only shows the schematic.
- Shows an alert and stops when no document is open or nothing is selected.

### Article

[Swap the positions of objects by dragging and dropping in a schematic with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/nb8f874af2c0e)

### Update History

- v1.13.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.13.3 (2026-12-30) Fixed text and badges in the schematic being measured at the wrong size, which pushed text off center or out of its frame (shared part updated)
- v1.13.2 (2026-12-28) Fixed an issue where Swap Appearance Only added a black stroke to text without one
- v1.13.1 (2026-12-28) Swap Appearance Only no longer swaps the font, size, etc. of text, which made it look as if the text itself had been swapped. Renamed Rows and Columns to Auto Group, with Rows (Horizontal) and Columns (Vertical). Grouped Cycle, Reverse and Transpose in a new Order panel, stacked vertically. Rearranged the panels (Auto Group, Order and Options on the left; On Drop and Position Reference on the right). Split Settings into Red Frame and Selection Display panels. Cycle is now dimmed when only two objects are selected. Shortened some Japanese labels in the On Drop and Options panels
- v1.13.0 (2026-12-28) Added Swap Clipped Contents Only to the On Drop panel
- v1.12.1 (2026-12-28) Moved the schematic drawing code into a shared part (behavior unchanged; three settings now start with SCHEMATIC_)
- v1.12.0 (2026-12-28) Added step-by-step undo and redo (Cmd+Z, Cmd+Shift+Z), Swap Appearance Only, Fit to the Other's Size, Swap Stacking Order Too, and pinning (Option-click)
- v1.11.0 (2026-12-28) The dialog now also opens when just two objects are selected. It opens with them already swapped, so you can go straight to the options
- v1.10.0 (2026-12-28) Added Swap Text Only to the On Drop panel. With just two objects selected, they are swapped right away without the dialog (hold Option while running to open it)
- v1.9.0 (2026-12-27) Added the Transpose button, which exchanges rows and columns. The row and column frames on the artboard are slightly thicker and semi-transparent. The bounding box is also hidden while the script runs (can be turned off in Settings). Arranged the panels in two columns (Rows and Columns and On Drop on the left; Position Reference, Cycle, Reverse and Transpose on the right), with the radio buttons on the left stacked vertically
- v1.8.2 (2026-12-27) Fixed the N, R and C keys, which did not work
- v1.8.1 (2026-12-27) The red frame starts fading as soon as you drop the shape
- v1.8.0 (2026-12-27) Rows and columns are also framed in gray (K60) on the artboard. Added keyboard shortcuts for None, Rows and Columns (N, R, C). The red frame now fades out. Renamed the Shift button to Cycle
- v1.7.0 (2026-12-27) Added the Rows and Columns panel to move whole rows or columns
- v1.6.0 (2026-12-27) Settings lets you choose whether to hide the selection edges while the script runs
- v1.5.0 (2026-12-27) Added the Shift button. While you drag a shape, its object is marked with a red frame on the artboard, which stays for 0.6 seconds after the drop (adjustable in Settings). Selection edges are hidden while the script runs. Changed the dialog title and the button layout. Renamed from SelectionSchematic to SwapObjectsByDragging
- v1.4.1 (2026-12-27) The drop position is highlighted in green while you drag
- v1.4.0 (2026-12-27) Added shape numbers, group frames and the Reverse button; the dialog now opens with the previous settings
- v1.3.1 (2026-12-27) Added the Reset button
- v1.3.0 (2026-12-27) Added the On Drop panel (Swap Two / Reorder) and the Position Reference panel (Keep Gaps / Keep Reference Point / Use Visible Size)
- v1.2.0 (2026-12-27) Added support for grids
- v1.1.0 (2026-12-27) Shapes can be dragged and dropped to reorder the objects
- v1.0.0 (2026-12-27) Initial version
