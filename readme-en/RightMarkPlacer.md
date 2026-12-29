# Place a mark in the gap between neighbouring objects

[![Direct](https://img.shields.io/badge/Direct%20Link-RightMarkPlacer.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/RightMarkPlacer.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RightMarkPlacer.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

## Overview

This script scans the selected objects from left to right (top to bottom when they are stacked vertically) and places a mark in the middle of the gap between each adjacent pair.

Use it to show the flow or the relationship between elements in a layout.

<img alt="The Place Marks Between Objects dialog" src="../png/ss-706-1050-144-20261011-053633-s.png" width="50%" />

## Main features

- Nine marks to choose from (`▶` / `>` / `>>` / `─` / `→` / `➡` / `─\` / `＋` / `×`)
- Places the same mark between every adjacent pair in the selection
- Works with vertical stacks too (detected from the arrangement; the marks point down)
- The width is calculated automatically (from the height for `▶` / `>` / `>>`, from the narrowest gap for the rest; it can also be typed in)
- A width you type is the drawn size of the mark
- Height (%), stroke width and position (horizontal / vertical) are adjustable
- Position accepts negative values and can be stepped with the stepper buttons or the arrow keys (to the next whole number in units that step by 1; Shift to the next multiple of 10)
- Follows the current ruler units (and the stroke unit setting for the stroke width)
- `▶` can be reshaped with Inset (up to 80% of the width) and rounded with Rounded corners
- `─\` takes an angle for the slash, supports round ends, and can be mirrored
- `>` / `>>` switch to a filled shape with Keep top and bottom edges horizontal (both draw the same width)
- `➡` is sized from the stroke width alone; its head is three times the stroke width tall
- White Outline adds a white outline behind the marks (with Offset and Joins settings)
- The preview is always shown, updates immediately, and is always cleaned up when the dialog closes
- Fit to Window zooms so the objects and the preview fill a given share of the window (65% by default); it is on by default, and Cancel restores the original view
- Tooltips explain the fields and the keyboard shortcuts
- Japanese and English UI

## Usage

1. Select two or more objects.
2. Run `RightMarkPlacer.jsx`.
3. Choose the shape and set the options (adjust while watching the preview).
4. Click OK to run.

## Shape panel

| Mark | Description |
| --- | --- |
| `▶` | Filled triangle. Inset dents its left edge; Rounded corners rounds it. |
| `>` | Stroked chevron. Keep top and bottom edges horizontal turns it into a filled shape. |
| `>>` | Two stroked chevrons. Gap sets the distance between them. Supports the horizontal option. |
| `─` | Horizontal line. |
| `→` | Stroked arrow (shaft plus head). |
| `➡` | Solid arrow. The shaft is drawn at the stroke width, then outlined and merged with the head. |
| `─\` | Horizontal line plus a slash. Angle sets the slope of the slash. |
| `＋` | Cross. |
| `×` | Diagonal cross (the cross rotated 45°). |

- Mirror horizontally flips the generated mark (disabled for `─` / `＋` / `×`). In a vertical stack it is labeled Mirror vertically and flips the mark upside down so it points up.
- For `>>`, Width is the width of a single chevron; the pair spans width × 2 + gap.
- For `×` alone, Width is the arm length shared with `＋`, so the drawn width is about 0.707 × the value.

## End Style panel

Chooses None or Round for the stroke caps and joins. It is disabled for the fill-only shapes (`▶` / `➡`).

## Options panel

| Item | Description |
| --- | --- |
| Height | Percentage of the combined height of the two adjacent objects, up to 200%. Unused for `─` / `＋` / `×` / `➡`. |
| Width | Drawn width of the mark. Clear it to calculate it automatically again (from the height for `▶` / `>` / `>>`, from the narrowest gap for the rest). |
| Inset | The dent in the left edge of `▶`, up to 80% of the width (the steppers and arrow keys stop there too). |
| Gap | Distance between the two chevrons of `>>`. Negative values are allowed. |
| Stroke | Stroke width. The minimum is the equivalent of 0.25 pt, and the alert states it in the unit on screen. Unused for `▶`, which is fill-only. |
| Angle | Slope of the slash in `─\`, up to 89°. |
| Keep top and bottom edges horizontal | Draws `>` / `>>` as a filled shape with horizontal top and bottom edges. |
| Rounded corners | Rounds the corners of `▶` (with or without an inset). |

- Items that do not apply to the current shape are dimmed, including their label and unit.
- Typing a width stops the automatic calculation; clearing the field turns it back on.
- Height, width, angle and position return to the defaults of the shape you switch to. The stroke width carries over between the stroked shapes (`➡` keeps its own, since it is the shaft thickness).

### Sizing of `➡`

`➡` is sized from the stroke width alone. Height is unused.

| Stroke width | Shaft | Head height | Head depth |
| --- | --- | --- | --- |
| 3.6 pt (default) | 3.6 pt | 10.8 pt | 5.4 pt |
| 5 pt | 5 pt | 15 pt | 7.5 pt |

- The head is three times the stroke width tall (`SOLID_ARROW_HEIGHT_TO_STROKE_RATIO`).
- Its depth is half its height, capped at 90% of the width (`MAX_ARROW_HEAD_RATIO`).
- `→` caps the depth of its head the same way, so the head never exceeds Width, while its height still follows Height.

## Position panel

| Item | Description |
| --- | --- |
| Horizontal | Shifts the mark left or right. Negative values are allowed. |
| Vertical | Shifts the mark up or down. Negative values are allowed. |

- Both reset to 0 when the shape changes.

## White Outline panel

Places a white copy behind each mark and turns it into an outline with the Outline Stroke and Offset Path effects. The mark and its outline are grouped.

| Item | Description |
| --- | --- |
| White Outline | Adds the outline when checked (off by default). |
| Offset | Width of the outline (the Offset Path amount) in ruler units. Starts at the equivalent of 1 pt (`WHITE_EDGE_DEFAULT_OFFSET_PT`). |
| Joins | Miter or Round. Starts as Round with Round ends or Rounded corners, otherwise Miter, and is chosen again when the shape, end style or rounded corners change. |

## Keyboard

| Key | Action |
| --- | --- |
| `F` | Set the end style to None |
| `R` | Set the end style to Round |
| `V` | Toggle Mirror horizontally (Mirror vertically in a vertical stack) |
| `↑` / `↓` | Step the focused field by one step |
| `Shift` + `↑` / `↓` | Step while snapping to multiples of ten steps |
| `Option` (`Alt`) + `↑` / `↓` | Step by a tenth of a step |

- `F` / `R` / `V` do nothing while a modifier (`command` / `control` / `option` / `shift`) is held, so shortcuts such as `command` + `V` still work.
- `F` / `R` do nothing while the End Style panel is disabled (`▶` / `➡`), and `V` does nothing while Mirror horizontally is disabled (`─` / `＋` / `×`).
- The step size follows the unit: `1` for percent, degrees, pt, px, mm and Q/H, `0.1` for cm, and `0.01` for inches.

## Settings

These can be changed in the User settings section at the top of the script.

| Variable | Default | Description |
| --- | --- | --- |
| `MARK_COLOR_CMYK` | `[0, 0, 0, 100]` | Mark color (CMYK) |
| `MAX_HEIGHT_PERCENT` | `200` | Maximum height percentage |
| `MIN_STROKE_WIDTH_PT` | `0.25` | Minimum stroke width in points |
| `MAX_INSET_RATIO` | `0.8` | Maximum inset as a ratio of the width |
| `TRIANGLE_CORNER_RADIUS_RATIO` | `0.12` | Rounded-corner radius ratio for `▶` |
| `SLASH_ANGLE_DEFAULT` / `SLASH_ANGLE_MAX` | `35` / `89` | Slash angle and its maximum |
| `SOLID_ARROW_HEIGHT_TO_STROKE_RATIO` | `3` | Height of the head of `➡` as a multiple of the stroke width |
| `MAX_ARROW_HEAD_RATIO` | `0.9` | Maximum head depth of `→` / `➡` as a ratio of the width |
| `AUTO_WIDTH_GAP_RATIO` | `0.7` | Ratio of the gap used for the automatic width |
| `AUTO_WIDTH_GAP_RATIO_SMALL` | `0.35` | Ratio used for the automatic width of `＋` / `×` |
| `AUTO_WIDTH_CHEVRON_HEIGHT_RATIO` | `0.5` | Ratio of the height used for the automatic width of `>` / `>>` |

## Notes

- The script alerts and exits when no document is open or fewer than two objects are selected.
- It also alerts and exits when the active layer is locked or hidden.
- **No mark is created for a pair whose objects overlap or leave no gap.** When no pair could be filled, the alert appears before the dialog opens.
- The direction is detected from how the object centers are spread out. When they spread more vertically than horizontally, the objects are treated as a vertical stack and sorted top to bottom by the Y coordinate of their center; otherwise they are sorted left to right by the X coordinate. When no pair has a gap in the detected direction, the other direction is tried.
- In a vertical stack, each mark is drawn pointing right and then turned 90° clockwise so it points down. The Height and Width labels in Options swap: Width (%) is a percentage of the combined width of the two adjacent objects or of the gap, whichever is smaller (stacked objects are often much wider than the gap, so the width alone would make the marks overflow it), and Height is the vertical length of the mark (Inset is capped at 80% of the height). Keep top and bottom edges horizontal becomes Keep left and right edges vertical. The Horizontal / Vertical offsets keep their on-screen directions.
- Text is measured from its outlined bounds (the measurement copy is removed automatically). The measurements are kept until the dialog closes, so text is not re-outlined on every preview refresh.
- Marks are created on the current layer and left selected.
- Clicking OK keeps the previewed objects as the result.
- `➡` uses the Outline Stroke and Unite menu commands, so the selection changes during processing and is restored afterwards.
- The number of decimals shown follows the unit: two for pt and mm, more for inches and centimeters.

## Article

[DTP Transit Annex | note (Japanese)](https://note.com/dtp_tranist/n/nebac730ec187)

## Update history

- v1.7.7 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.6 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)
- v1.7.5 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.7.4 (2026-12-03): Fixed the script name and version not showing at the bottom left
- v1.7.3 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.2 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.0 (2026-11-03): Added support for vertical stacks (detected from the arrangement; marks pointing down are placed in the middle of each gap, top to bottom). In a vertical stack the dialog shows Mirror vertically and Keep left and right edges vertical, and swaps the Height and Width labels. When no pair has a gap in the detected direction, the other direction is tried. In a vertical stack the mark size is based on the smaller of the combined width and the gap
- v1.6.1 (2026-10-18): Fixed the Offset label in White Outline being cut off (the label column now fits the measured labels). Fixed the white outline sticking out square at the tip of → and of > with Keep top and bottom edges horizontal (the parts are now united before the offset). The stroke width now carries over when switching shapes (`➡` keeps its own)
- v1.6.0 (2026-10-18): Added White Outline (a white copy behind each mark, turned into an outline with the Outline Stroke and Offset Path effects, with Offset and Joins (Miter/Round) settings). Fixed the preview and the OK result keeping the old value after an expression was committed. Fixed an error when run with characters selected by the Type tool. Left-to-right sorting is now stable. Values with units (such as "1in") are converted to the field's unit. Clearing the width field now fills in the automatic value on commit instead of immediately, so it can be retyped (0 also means automatic). Fixed Rounded corners staying off after switching shapes, invalid Gap values silently becoming 0, and the steppers not moving in ft, yd and m. Added steppers to the Fit to Window percentage. Shortcut tooltips now read "(F)"
- v1.5.1 (2026-10-16): Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.5.0 (2026-10-11): Added Fit to Window (on by default). The preview is now always shown, and the Preview checkbox was removed
- v1.4.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.4.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.4.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.4.3 (2026-09-29): Dialog opacity changed to 98%
- v1.4.2 (2026-09-28): The button row is now built with the shared part. Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.4.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.3.4 (2026-09-22): Cleaned up the code (shared shape settings, smaller functions). Added tooltips to the fields, checkboxes and shortcuts. Fixed `F` / `R` switching the end style while `▶` / `➡` was selected, which then carried over to other shapes. Inset now stops at 80% of the width when stepped with the arrow keys too. Renamed settings variables (`TRI_CORNER_RADIUS_RATIO` → `TRIANGLE_CORNER_RADIUS_RATIO`, `ARROW3_HEIGHT_TO_STROKE_RATIO` → `SOLID_ARROW_HEIGHT_TO_STROKE_RATIO`)
- v1.3.3 (2026-09-19): Moved unit conversion to the shared unit table (no change in behavior)
- v1.3.2 (2026-08-01): Unified the shape-creation code; reorganized the label definitions and layout settings. Made Width the drawn size for every shape (fixing the mismatch between the stroked and filled `>` / `>>`), kept the heads of `→` / `➡` inside Width, sized `➡` from its stroke width (head height = stroke × 3, dropping the Stroke ×3 label), added unit-aware decimals and arrow-key steps, and moved the locked-layer and no-gap checks to startup
- v1.3.1 (2026-04-04): Fixed negative position values when stepped with the arrow keys
- v1.0.0 (2026-03-28): Initial version
