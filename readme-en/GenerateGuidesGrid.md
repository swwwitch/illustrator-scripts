# Divide an artboard into a grid of guides

[![Direct](https://img.shields.io/badge/Direct%20Link-GenerateGuidesGrid.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/GenerateGuidesGrid.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/GenerateGuidesGrid.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- A script for Illustrator that divides an artboard, or the bounding box of the selection, into the specified rows and columns and generates grid guides.
- It can also draw the artboard edges, draw the cells as rectangles (with round corners and center points), and export the current settings as a preset.

<img alt="" src="https://www.dtp-transit.jp/images/ss-738-1182-72-20250713-082813.png" width="80%" />

### Main Features

- Choose the target: the selected objects, the active artboard, or all artboards
- Set rows and columns with row/column gutters (gutters can be linked)
- Set top/bottom/left/right margins individually, or link them with the link icon to apply one value to all
- Extend the guides beyond the artboard by a given distance
- Draw guides on the four edges of the artboard ("Artboard Edges"); an edge with a zero margin is skipped because it would coincide with the outer grid guide
- Add a vertical guide at the horizontal center of every cell ("Split Each Cell Horizontally")
- Draw the cells as rectangles (own layer, opacity, round corners, center points)
- Clear existing guides (applied as soon as the box is checked)
- Apply a built-in preset and export the current settings as a preset
- Live preview that follows every change
- Toggle between Outline and Preview view
- Automatic Japanese / English UI switching

### How to Use

1. Select the objects to target (or make the artboard active) and run the script
2. Configure rows, columns, margins, and so on in the dialog (changes appear in the live preview)
3. Click OK to commit

### Options

- **Target**: selected objects / artboard / all artboards ("Selected Object(s)" is dimmed when nothing is selected, "All Artboards" when the document has a single artboard)
- **Original object** (when the target is the selection): remove / keep / convert to guides
- **Rectangles**: draw each cell as a rectangle; opacity via the slider
- **Round corners**: apply the Round Corners live effect to each rectangle; the radius is set by value
- **Show center point**: show the center point of each rectangle in the Attributes panel (applied on OK)
- **Draw guides**: draw the grid guides
- **Guide extension**: how far the guides run past the artboard
- **Artboard edges**: draw guides on the four edges of the artboard (dimmed when the target is the selection)
- **Split each cell horizontally**: add a vertical guide at each cell's horizontal center
- **Clear existing guides**: remove the existing guides in the `grid_guides` layer (dimmed when "Draw Guides" is off)

### Notes

- Guides are created in the `grid_guides` layer and cell rectangles in the `cell-rectangle` layer; the guide layer is locked after OK.
- "Clear existing guides" only affects guides in the `grid_guides` layer. All of them are removed when the target is all artboards; otherwise only the guides on the active artboard are removed.
- A target is skipped when the margins or gutters are so large that the cell width or height would be zero or less.
- A blank or invalid row/column count is treated as 1. When the settings cannot draw a grid, existing guides are left alone even if "Clear existing guides" is checked.
- A text range selected in text-editing mode is not treated as a selected object.

### Difference from Column Setup

- The target is the artboard (Column Setup targets a path)
- The guide length is adjustable (Column Setup draws long guides)
- Top, bottom, left, and right margins can be set individually
- Settings can be stored as presets
- The generated rectangles go on their own layer at 15% opacity

### note

https://note.com/dtp_tranist/n/n7adc7290b607

### Original / Acknowledgements

Sugasawa-kun β  
https://note.com/sgswkn/n/nee8c3ec1a14c

### Update History

- v1.8.16 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250424): Initial version
- v1.0.1 (20250427): Added guides, bleed guides, and preset export feature
- v1.7.1 (20260827): Added "Artboard Edges"; clearing existing guides now applies as soon as it is checked and is scoped to the target; fixed duplicate guides, empty-field errors, and modal preview alerts; fixed preset unit conversion; reorganized the UI layout and naming
- v1.7.2 (20260827): Artboard edges are no longer drawn on a zero-margin side; a blank row/column count is treated as 1; existing guides are kept when nothing can be drawn; "Clear Existing Guides" is disabled while "Draw Guides" is off; fixed the enabled state of the fields after loading a preset; widened the numeric fields so converted units fit; fixed the notification and rollback when a preview step fails
- v1.7.3 (20260913): Guides are now created directly on their destination layer, so a locked active layer no longer breaks them; fixed a surplus undo rolling back the user's own work when the preview drew nothing; artboard edges are now drawn even when the grid cannot be; fixed the right alignment of the row/column labels; a dimmed "Extension" no longer applies while "Draw Guides" is off; fixed the cleanup of the "Show Center" action; made the cell fill color and the single-artboard path cheaper
- v1.8.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.8.1 (20260928): Replaced the Link checkbox with a link icon
- v1.8.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.8.2 (20260928): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure. The button row is now built with the shared part
- v1.8.3 (20260929): Dialog opacity changed to 98%
- v1.8.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.8.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.8.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.8.7 (2026-10-03): Clicking a field label (Number, Gutter, and the margin labels) now focuses its field
- v1.8.8 (2026-10-03): Number fields now show the unit inside the field; removed the unit from the panel title and beside the fields
- v1.8.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.8.10 (2026-10-29) Unit conversion now uses the shared unit table; fixed ruler units ft/in, m, yd and ft being treated as points
- v1.8.11 (2026-10-29) Number fields now show units like the other scripts ("in" for inches, "H" for Ha)
- v1.8.12 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.8.13 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.8.14 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.8.15 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

