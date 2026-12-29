# A persistent palette that scales the selection

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartScalePalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/transform/SmartScalePalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartScalePalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- A persistent palette that scales the selected objects.
- Specify a percentage or the finished width and height.
- With Preview on, the result shows as you go and Commit applies it and closes the palette. With Preview off, Apply scales the objects and the palette stays open, so you can change the selection and run it again.
- With Each Object, objects scale individually while the left/right and top/bottom edges of the whole selection stay put.

### Main Features

#### Size

- Scale (%): stepper buttons left of the field and the arrow keys step the value
  - ↑↓ = to the next whole number (1.5 → 2)
  - Shift+↑↓ = to the next multiple of 10 (232 → 240)
  - Option(Alt)+↑↓ = ±0.1
- Width / Height: shows the current size of the whole selection (ruler units); entering a target size works out the scale
  - The current size is measured again when you return to the palette and right before Apply
  - When a width or height was entered last, the scale is recomputed from the new measurement to reach that size
  - With the link toggle on the right the aspect ratio is kept; when off, width and height scale separately (the scale field stays empty while they differ)
- Buttons in the right column: 50%, 100% and 200% set the value; +10%, -10%, +1% and -1% add to the current scale. With Relative off they add to or subtract from the original size (-10% twice: 100→90→80); with it on they multiply the current scale (100→90→81)

#### Mode, Anchor and Options

- Mode: As a Whole (the whole selection as one) or Each Object. "As a Whole" never groups the objects, so stacking order and hierarchy stay intact
  - Each Object options: Left & Right Edges and Top & Bottom Edges keep the edges of the whole selection while each object scales. Objects at an edge anchor there, and those in between by their position (the reference point is not used in a pinned direction). With both off, Each Object behaves as usual
- Reference Point: any of the nine reference points. The bounds follow the "Use Preview Bounds" preference: including strokes and effects when on, path geometry when off
- Options: whether Corners, Strokes & Effects, Patterns and Gradients scale (corners and strokes & effects switch the Illustrator preferences only while scaling and restore them afterwards)

#### Buttons

- Close: closes the palette (Esc)
- Reset: returns the scale to 100% and every setting to its default
- Preview: shows the result as you change values or click buttons (nothing is committed until Apply)
- Apply: scales the selected objects (reads Commit while Preview is on, and commits the previewed result and closes the palette)

### Process Flow

1. Run the script to open the palette
2. Select objects and set the scale (or width and height), mode, reference point and options
3. Check the preview, then Commit (Apply when Preview is off) scales them (undo with Illustrator's Undo)

### Notes

- The preview uses copies of the selection and hides the originals for the time being. Each preview update adds steps to Illustrator's undo history
- Leaving the palette (clicking the document, for example) clears the preview, and returning to the palette rebuilds it, so a preview is never saved
- A file saved or left with a preview still shown is put back the next time the palette is used (the hidden originals are shown and the preview copies deleted)
- After editing the script, close the open palette before running it again (otherwise the old code keeps running)

### Update History

- v1.2.15 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250831) : Initial version
- v1.1.0 (20260929) : Added to the repository. Fixed stroke widths getting thinner even when enlarging. "As a group" no longer groups temporarily, so stacking order and hierarchy stay intact. Added stepper buttons to the number field. "Stroke Width" renamed "Strokes & Effects" and now scales effects too. Added "Corners". Added scale buttons (50%, 100%, 200%, ±10%, ±1%) in a right column. Buttons moved into one row at the bottom. Added a Size panel holding the scale plus width and height fields with a link toggle. Removed "Use preview bounds"; the preference is followed instead. The Target, Reference Point and Options panels sit side by side in three columns. The target choices were renamed Each Object / As a Whole, the anchor panel was renamed Reference Point, and the scale field shows %. Added tooltips. The anchor now offers all nine reference points instead of top left or center. Turned into a persistent palette and renamed from SmartScale.jsx to SmartScalePalette.jsx (the preview was dropped; Apply runs the scaling). The palette reopens where it was last closed. Title changed to "Smart Scale"
- v1.2.0 (20260929) : Added Preview (shows the result as you change values or click buttons). Renamed the Target panel to Mode and added Left & Right Edges and Top & Bottom Edges as Each Object options (scale each object while the edges of the whole selection stay put). Added Relative, which makes the ± buttons multiply the current scale. With Preview on, Apply reads Commit and closes the palette after committing. The button row now has Close and Reset on the left, Preview and Apply on the right. Esc now closes the palette. The reference point widget is drawn darker. Fixed an error when enabling or disabling the width and height fields
- v1.2.1 (20260930) : Fixed an error when running with characters selected by the Type tool
- v1.2.2 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.2.3 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.2.4 (2026-10-01) Fixed Esc not closing the palette while the preview was shown
- v1.2.5 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.6 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.2.7 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.8 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.9 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.10 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.2.11 (2026-12-15) Fixed the result of an expression (such as 50*2) typed in the scale or size field sometimes not being applied
- v1.2.12 (2026-12-15) While a reply is late (after a timeout) nothing more is sent and an alert says so; pressing again could scale twice. A preview that timed out is also cleared when the palette closes
- v1.2.13 (2026-12-15) Fixed saving while the preview was shown storing the hidden originals together with the preview copies (leaving the palette now clears the preview and returning rebuilds it). A leftover preview is put back the next time the palette is used
- v1.2.14 (2026-12-15) Fixed the preview sometimes keeping the previous value when a value was changed while the palette was busy (it is now redrawn with the current value afterwards). Clicking Close while busy no longer nests a blocking send. The stroke and corner preferences are now always restored, even when scaling fails. Each time the palette opens it looks for leftover previews again (including one brought back by undoing after Commit)

### Script info

- Version: v1.2.15
