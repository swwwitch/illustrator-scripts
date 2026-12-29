# Tidy up a ruled table and center texts in its cells

[![Direct](https://img.shields.io/badge/Direct%20Link-ArrangeLikeTableCells.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/table/ArrangeLikeTableCells.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArrangeLikeTableCells.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

In a table drawn with an outer frame and rules, adjusts the frame size, the rule spacing and the stroke weights, then centers each text in its cell, keeping Latin baselines aligned.
With only texts, only vertical or horizontal rules, or rules crossed by a single rule in the other direction selected, it draws the missing frame and rules.
It can also round the frame corners, fill the cells with random gray tints, and turn each text into area type the size of its cell.

### Features

#### Tables from texts alone

- Run the script with only texts selected (no frame or rules) to work out the columns and rows from their layout and draw a frame rectangle and rules (no fill, 1 pt black stroke)
- The new table opens with "Fit to text" for both rule spacings, and Width and Height packed to the texts plus a margin of 0.4 times the text size on every side
- Closing with Cancel or Esc removes the frame and rules that were drawn

#### Tables with only vertical or horizontal rules

- Select two or more vertical rules without horizontal ones (or the other way round) together with the texts, and the script adds two lines joining the ends of the outermost rules to close the frame (the stroke is taken from an outer rule)
- The dialog opens with "Convert frame to rectangle" on, so OK turns the frame into a single rectangle (turn it off to keep the added lines)
- When a single horizontal rule crosses two or more vertical rules (or a single vertical rule crosses horizontal ones), that rule becomes one side of the frame and one line is added across the ends on the side where the vertical rules run longer (its stroke is taken from the crossing rule). The vertical rules sticking out on the other side and the horizontal rule sticking out past the outer vertical rules are trimmed to the frame corners. The frame stays as lines
- Closing with Cancel or Esc removes the added lines

#### Size

- "Width" / "Height" change the size of the frame (prefilled with its current size; the frame and rules are scaled from the top-left corner, keeping stroke widths and text sizes)
- "Preview bounds" makes Width and Height include the stroke weight (initially follows Illustrator's "Use Preview Bounds" preference; changing the stroke weight keeps the size including the stroke)

#### Frame

- "Convert frame to rectangle" replaces the four rules forming the frame with a single rectangle in the same place (the stroke is taken from the top rule)
- "Convert frame to four lines" replaces the frame rectangle with four lines (top, right, bottom, left) in the same place (the stroke is taken from the rectangle; the fill is not kept)
- "Round corners" applies the Round Corners effect with the given radius to the frame rectangle
- "Capsule shape" applies the Round Corners effect with half the shorter side of the frame as the radius, making both ends semicircles (overrides "Round corners")

#### Vertical / Horizontal Rule Spacing

- Each panel chooses how the rules inside the frame are placed in its direction (a direction with no rules is dimmed; Option-click to set the other direction the same way)
  - Even: spaces the rules evenly
  - Fit to text: sizes each column (row) to its texts, with equal space on both sides of them
  - Keep: leaves the rules where they are (they are scaled with the frame when its size changes)
- Both ends of adjusted two-point rules are snapped to the sides of the frame

#### Stroke Color and Weight

- "Adjust stroke weight" makes the stroke weights of the frame and rules the same
  - Max: matches the thickest stroke
  - Min: matches the thinnest stroke
  - Average: matches the average stroke weight (the value is shown next to the option)
  - Specified: uses the value in the field (prefilled with the most common weight)
- "Stroke color" applies the swatch color to the strokes of the frame and rules. Click the swatch to pick a color in Illustrator's Color Picker (initially the color of the first stroke; picking a color turns "Stroke color" on)

#### Text

- "Center in cells" moves each text to the center of the cell formed by the frame and rules (horizontally by its glyph outlines, vertically by the band from the baseline to the cap height, so ascenders and descenders do not shift the baseline)
- "Align center" sets the paragraph alignment to center
- "Text color" applies the swatch color to the fill of the selected texts. Click the swatch to pick a color in Illustrator's Color Picker (initially the color of the first character of the first text; picking a color turns "Text color" on)

#### Cells

- "Create cell shapes" adds a rectangle filled with gray in each cell, sent to the back
- "Fill" chooses how the cell shapes are filled
  - Same tint (K15): every cell is filled with K15
  - Random tints: each cell gets a random tint from K10 to K60
- "Group" puts the cell shapes in one group (when off, they stay separate)
- "Convert to area type per cell" replaces each text with area type the size of its cell (centered horizontally, with the vertical alignment in Area Type Options set to Center)

#### Options

- "Grayscale" makes the strokes of the selected paths and the fill of the texts black (100% gray), converts path fills (such as the fill of an existing frame rectangle) to grayscale of the same lightness, and fills the cell shapes with grayscale colors (grayscale even in CMYK documents, not K-only CMYK). While it is on, "Stroke color" and "Text color" are unavailable

#### General

- Numeric fields step with the up/down buttons and arrow keys (Shift snaps to 10s, Option steps by 0.1). Width, height and radius use the ruler units; the stroke weight uses the stroke units
- The preview updates while you type
- The preview is always on. Closing with Cancel or the Esc key restores everything
- Option (Alt)-click either rule checkbox to toggle both at once
- Texts and rules inside groups and compound paths are included

### Usage

1. Select the texts together with the outer frame and the rules (the frame and rules alone also work). Selecting only texts without any rules draws the frame and rules for them. With only vertical or only horizontal rules, the missing two sides of the frame are added.
2. Run the script. The dialog opens and the preview is shown.
3. Set the frame, rule, text and cell options, then confirm with OK.

### Notes

- Cell borders are the vertical and horizontal segments of the selected paths (the four sides of a rectangle and a single rule are treated alike). The nearest border on each side of a text's center forms its cell.
- Texts with no enclosing cell are left in place, and their count is reported at the end.
- Glyph bounds are measured by outlining a duplicate of the text, so ascender and descender space does not affect the result.
- The outer frame is the closed path with the largest area in the selection. Even when the rules extend beyond the rectangle, the rectangle defines the cell area. Without a closed path, a frame drawn with four rules is used (left and right at the outermost vertical rules, top and bottom at the outermost horizontal rules); those four rules are not moved when adjusting the spacing, get projecting caps so the corners close, and are trimmed to run from corner to corner when the rule spacing is adjusted.
- A rule is a thin open path at least 20% as long as the matching side of the frame, lying entirely inside the frame across its stroke (a line on a frame edge counts as the edge). Lines tilted by up to about 1 degree are treated as vertical or horizontal.
- Changing "Width" / "Height" scales the anchor points of the frame and rules from the top-left corner. Texts are not scaled; with "Center in cells" on, they move to the centers of the resized cells.
- "Fit to text" uses the widest text in each column. A column with no text gets only the shared space. If the texts do not fit in the frame, the width is divided by the ratio of the text widths with no extra space.
- Only rules with two anchor points are snapped to the frame. To keep the rule lengths (for example, when the rules are drawn with gaps from the frame), set `MATCH_RULE_LENGTHS` at the top of the script to `false`.
- "Convert frame to rectangle" is available only when there is no closed path and the frame is drawn with four rules. The rectangle has no fill and takes the stroke color, weight and dashes from the top rule (if the four sides differ in color, the top one is used).
- "Round corners" is available when the frame is a rectangle (a closed-path frame, or with "Convert frame to rectangle" on). It is applied as an effect, leaving the path shape unchanged. Cell fills are rounded by the same radius at the frame corners only.
- "Capsule shape" is available under the same condition as "Round corners". The radius is half the shorter side of the frame path (without the stroke) after "Width" / "Height" are applied. Rules are not trimmed to the curve, so rules within the semicircular ends stick out of the frame.
- "Stroke color" only changes paths that have a stroke. "Adjust stroke weight" also adds a stroke to paths without one (in the color of the "Stroke color" swatch). Max, min and average are taken from the stroke weights of the frame and rules at launch.
- Cell shapes use a K-only CMYK color in CMYK documents and grayscale in RGB documents. With "Random tints", each cell gets a random tint that stays the same while the preview updates. The fills are sent to the back of the layer (or group) holding the backmost selected item. If the frame rectangle has a fill, the cell fills are hidden behind it.
- With only texts selected, texts whose glyph bounds overlap horizontally form a column and texts that overlap vertically form a row; a rule is drawn in the middle of the gap between neighboring columns (rows). A long text spanning several columns merges them into one. The frame and rules are placed just in front of the frontmost selected item, in its layer (or group). The margin ratio and the stroke weight can be changed with `AUTO_TABLE_PADDING_EM` and `AUTO_TABLE_STROKE_WIDTH_PT` at the top of the script.
- "Convert to area type per cell" applies to horizontal point type and area type with a cell found (vertical type and type on a path are left as they are). Point type is converted to area type. Area type is first converted to point type and then rebuilt (only frames that are not threaded; the original frame shape and inset spacing are not kept). The frame runs between the cell edges (the stroke centers) with an inset spacing of 0. Text wider than the cell wraps, and text that does not fit overflows and is hidden. The vertical centering and turning off Auto Size are set with actions after OK. While previewing, the text is shown with a Fixed first baseline at its centered position, so it may shift slightly once confirmed. After OK, the new area type is selected.
- The initial values can be changed with `RULE_SPACING_MODE`, `CONVERT_FRAME_TO_RECT`, `ROUND_CORNERS`, `CORNER_RADIUS_PT`, `CAPSULE_SHAPE`, `APPLY_STROKE_COLOR`, `MATCH_STROKE_WIDTHS`, `STROKE_WIDTH_MODE`, `CREATE_CELL_SHAPES`, `CELL_FILL_MODE`, `FILL_UNIFORM_TINT`, `GROUP_CELL_FILLS`, `CONVERT_TO_AREA_TEXT`, `FILL_TINT_MIN`, `FILL_TINT_MAX`, `CENTER_IN_CELLS` and `JUSTIFY_CENTER` at the top of the script.

### Article

[Introduction article (Japanese)｜DTP Transit 別館](https://note.com/dtp_tranist/n/n22aa0e767930)

### Update History

- v1.10.5 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.10.4 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.10.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.10.2 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.10.1 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.10.0 (2026-10-30) Added the Options panel below the Cells panel, with "Grayscale" (black strokes and text, grayscale path and cell fills)
- v1.9.0 (2026-10-30) Added "Text color" to the Text panel (applies the color picked in the Color Picker to the fill of the selected texts)
- v1.8.0 (2026-10-27) Added "Capsule shape" to the Frame panel (applies the Round Corners effect with half the shorter side of the frame as the radius, making both ends semicircles). Fixed cell fills not being rounded by more than half their shorter side (a cell rounded only at a frame corner can now be rounded across its full side)
- v1.7.3 (2026-10-27) The script now also runs with two or more vertical rules crossed by a single horizontal rule (or the other way round): the horizontal rule becomes one side of the frame, a line is added across the ends on the side where the vertical rules run longer, and the overhanging rules are trimmed to the frame corners (the frame stays as lines)
- v1.7.2 (2026-10-27) "Convert to area type per cell" now warns when Auto Size cannot be turned off or the text cannot be centered vertically. Fixed lines and rectangles made from rules inside a compound path becoming part of that compound path
- v1.7.1 (2026-10-27) "Convert to area type per cell" now also rebuilds existing area type the size of its cell, converting it to point type first (frames that are not threaded)
- v1.7.0 (2026-10-27) Added "Convert to area type per cell" to the Cells panel (replaces each text with vertically centered area type the size of its cell). Moved the Text panel to the bottom of the left column. The script now also runs with only vertical (or only horizontal) rules (it adds lines joining their ends to close the frame and opens with "Convert frame to rectangle" on)
- v1.6.0 (2026-10-27) The script now also runs with only texts selected, without a frame or rules (it works out the columns and rows from their layout, draws a frame rectangle and rules, and opens with the table packed to the texts). "Adjust stroke weight" now also adds a stroke to a frame or rules without one (the weight was not applied to them)
- v1.5.1 (2026-10-25) "Convert frame to four lines" is now available only for an unrotated rectangle (disabled for diamonds or curved four-point paths, paths inside a compound path, and clipping paths)
- v1.5.0 (2026-10-25) Added "Convert frame to four lines" (the reverse of "Convert frame to rectangle"; available when the frame is a four-point rectangle)
- v1.4.3 (2026-10-21) Short rules that stick out of the frame or start partway through a cell are now recognized (a rule whose center lay outside the frame was not treated as a rule, and a rule not reaching the text height did not divide cells)
- v1.4.2 (2026-10-21) "Center in cells" now centers vertically by the band from the baseline to the cap height instead of the glyph outlines (baselines in adjacent cells no longer mismatch because of ascenders or descenders, as with "Lorem" and "Lorem ip")
- v1.4.0 (2026-10-20) Added the Stroke Color and Weight panel, replacing "Match stroke weights" with "Adjust stroke weight". Added "Stroke color" (change the stroke color in the Color Picker). The stroke weight can now be set to "Max", "Min", "Average" (the average is shown next to it) or "Specified". Removed "Match rule lengths to frame" from the dialog; it is now always on (configurable with `MATCH_RULE_LENGTHS`). Moved the Text panel to the bottom of the right column. Moved Width and Height from the Frame panel to a new Size panel and added "Preview bounds" (Width and Height include the stroke weight). Replaced the Rules panel ("Adjust vertical / horizontal rule spacing" and "Spacing") with the Vertical Rule Spacing and Horizontal Rule Spacing panels of radio buttons ("Even", "Fit to text", "Keep"), so each direction can be placed differently. Edges are hidden while the script runs (restored on exit)
- v1.3.1 (2026-10-20) The script now runs with only the frame and rules selected, without texts (the Text panel and "Fit to text" are disabled)
- v1.3.0 (2026-10-20) The Cells panel now has "Create cell shapes" with a choice of fill ("Fill": "Same tint (K15)" / "Random tints" (K10-K60)). A frame drawn with four rules now gets projecting caps automatically. The dialog now has two columns (Rules and Text on the left, Frame and Cells on the right). Removed the Preview checkbox; the preview is now always on
- v1.2.0 (2026-10-20) Added the Frame panel with "Width" / "Height" (scale the frame and rules from the top-left corner), "Convert frame to rectangle" (replaces the four rules forming the frame with a single rectangle in the same place) and "Round corners" (applies the Round Corners effect to the frame rectangle). Added "Match stroke weights" to the Rules panel, and "Fill with random tints" (a random gray from K10 to K60 in each cell) and "Group" to the Cells panel. Numeric fields now have up/down buttons, and the preview updates while you type. Renamed the options to "Adjust vertical rule spacing", "Adjust horizontal rule spacing" and "Match rule lengths to frame", and the dialog title to "Arrange Like a Table". The dialog now opens where it was last closed instead of moving sideways to avoid the selection. Fixed the rectangle not being used as the frame when the rules extend beyond it (a closed path, when present, is now always the frame). Slightly tilted lines (up to about 1 degree) now count as cell borders and as rules forming a frame. Lines lying on a frame edge are no longer redistributed as rules
- v1.1.0 (2026-10-20) Rules can now be redistributed in a frame drawn with four rules instead of a rectangle (the positions of the outermost rules form the frame, and "Match rule lengths" also trims the four frame rules to run from corner to corner)
- v1.0.0 (2026-10-20) Initial release
