# Align to guides or artboard edges

[![Direct](https://img.shields.io/badge/Direct%20Link-AiAlignToArtboardPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/AiAlignToArtboardPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiAlignToArtboardPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A persistent palette that aligns the selection to the artboard. A 3×3 grid of buttons moves the selection in eight directions, stepping the destination outwards on each press: the guide, the artboard edge, then the bleed. It also draws margin and division guides. With a single object selected, an Align panel not set to Align to Artboard is detected and reported, and nothing is moved.

- Buttons: a 3×3 grid (eight around the edge plus the middle) with two centre buttons below it; every one runs immediately on click
	- The eight outer buttons step the destination outwards on each press: the guide they would run into in that direction, then the artboard edge, then the bleed. A diagonal moves to both edges at once. A multiple selection is not grouped: every object moves by the same distance, so it moves as one. Change Justification applies
	- The middle button centres on both axes, **inside the margin** where one is set. **Option-click centres on the artboard** instead
	- The two buttons below centre on one axis each, inside the margin; Option-click centres that axis on the artboard
	- Each icon shows a rule at the destination edge with the object pushed against it; on the three centred ones the rule runs through the object instead
- Margin: the inset from each artboard edge, set individually for top, bottom, left and right (unit follows the ruler). The left/right/top/bottom alignments and the three centred ones are affected; the arrow buttons do not use it
	- On the edge alignments, Option-click ignores the margin and sits flush against the artboard edge; on the three centred ones it centres on the artboard
	- Pressing again once the selection already sits at the margin carries it on to the artboard edge beyond it (and it stays there on any further press)
	- The fields step to the next whole number with the stepper buttons on their left or with ↑↓ (1.5 → 2; Shift = to the next multiple of 10 / Option = ±0.1); negative values are clamped to 0
	- The four fields sit in a cross (3×3) with the Link icon in the middle. While it is on, Top alone decides all four sides and the other three are dimmed (on by default); turn it off to set them individually
	- While Add Guides is off, all four fields and Link are dimmed together (their values are kept)
	- The starting value depends on the ruler unit (5 for mm, 20 for pt / px / Q, 0.5 for cm, 0.25 for inches). Until a value is typed in, changing the ruler unit swaps in that unit's starting value
	- Turning Add Guides on turns Link on as well and levels the four values off, since an even inset is the usual case
	- The ruler unit is shown inside each field ("5 mm"). A value typed with another unit is converted to the ruler unit
	- Add Guides: draws a rectangle guide inset from the artboard edges by the margin. That guide is a destination for the arrow buttons as well, and **it stays when the palette closes**
- Division & Edge Guides: draw guides that split the area inside the margin into rows and columns, and guides on the four artboard edges. The division is None, Cross or Custom
	- None: no division guides (default)
	- Cross: one horizontal and one vertical guide through the centre of the area inside the margin
	- Custom: split into the given number of Rows and Columns; a count of 1 draws no guide on that axis
	- Gutter: the space between two rows or two columns. Above zero, each split gets a guide on both sides (unit follows the ruler; available under Custom only)
	- Extension: how far the division guides reach outside the artboard. At zero they span the artboard's width and height
	- Artboard Edges: also draw guides on the four edges of the artboard, reaching outside by the extension. It works independently of the division settings
	- The guides are drawn on the "_guide" layer under the name `AiAlignToArtboard-divide`. As with the margin guide, every redraw deletes the existing guides of that name first. They are destinations for the arrow buttons as well
- Options
	- Align to Selection: when on, aligns **the selected objects to each other**, ignoring guides, the artboard, the margin and the bleed (off by default). The outer eight buttons move each object to that edge of the whole selection's bounds, and the three centre buttons to its centre. It needs two or more objects. See the notes for details
	- Preview Bounds: align using the visible bounds, including stroke and effects (off by default)
	- Align to Glyph Bounds: toggles point type and area type together (on by default); Option-click treats it as on even when unchecked. Symbol instances are covered too — the type inside them is measured and aligned to its glyph bounds
	- Both are written to the preferences only for the duration of an align, and the previous values are restored afterwards
	- Change Justification: match the justification of a lone single-line text object to the horizontal alignment (on by default) — left align to left, horizontal center to centered, right align to right. Vertical alignments leave it alone. Dimmed while no text is selected
	- Optical Adjustment: for centered point type, measure each line's glyph center and kern the start of the line to pull it toward the center (on by default, 35% strength). This keeps lines from looking off because of the space in a trailing 、 or a leading 「. Kerning you set by hand at the start of a line is kept and the adjustment is added on top. When it is off, aligning takes back only what this script added (the values it wrote and the ones before them are kept in a tag on the text object; a position you have since changed by hand is left alone). Applies to the align buttons, not the outer move buttons. Dimmed while no text is selected
	- Align to Bleed: adds the bleed outside the artboard as the **stop after the artboard edge** (on by default). The amount comes from `BLEED_MM` at the top of the script (3 mm by default); being a print value it never follows the ruler unit
	- Per Artboard: aligns each selected object to **the artboard it sits on** (off by default). Objects sharing an artboard still move together as one block, and the outer buttons follow the same rule. Margin and divide guides are drawn on every artboard, not just the active one. It is dimmed in a document with only one artboard
- Keyboard: Esc closes the palette; ↑↓←→ fire the four side move buttons (the diagonals have no key); C centres horizontally, M vertically and X on both axes; B toggles Align to Bleed; S toggles Align to Selection
- A status line at the bottom reports the result (aligned / moved / nothing selected / wrong align target / error). Text too long for the fixed width can be read in full by hovering over it

DOM work (selection, alignment, moving, the margin offset, and reading/writing the preferences) is delegated to the main engine via BridgeTalk.

### How it works

The centred buttons:

1. Check the document and the selection
2. If characters are selected, reselect the text objects instead
3. Make the artboard holding the selection the active one
4. Take the stop after the one the selection currently sits on (margin → artboard edge → bleed) as this run's destination
5. Remember the current preferences, then write Preview Bounds and Align to Glyph Bounds as checked and redraw so the align commands pick them up
6. On a horizontal alignment, match the justification of a lone single-line text object
7. For a single object, run the align command, confirm the align target (restore the justification and stop if it is not the artboard), then move inward by the margin. For a multiple selection, measure the bounds around all of it without grouping, and move every object by the distance to the destination
8. Redraw, then restore the remembered preferences
9. For a single object, if Align to Glyph Bounds is on and it is a text object or a symbol, measure the glyphs and cancel out any offset from the target
10. If Add Guides is on, redraw the rectangle guide at the margin

Arrow buttons:

1. Check the document and the selection (if characters are selected, reselect the text objects instead)
2. Make the artboard holding the selection the active one
3. Measure the selection bounds as Preview Bounds and Align to Glyph Bounds are checked (without writing the preferences)
4. Look for a guide that edge would run into in that direction; use it if found, otherwise the artboard edge (a diagonal looks on both axes)
5. Move every selected object by the distance that puts that edge on the destination, without grouping (a diagonal applies both axes in one move)

### Notes

- With the palette's Align to Selection off and a single object selected, the align target (selection / key object / artboard) follows the Align panel. **With the Align panel set to "Align to Selection" nothing moves, because there is only one object.** Set "Align to Artboard" before running. A multiple selection does not use the align commands: the bounds around it are measured and it is moved by the difference, whatever the Align panel says.
- With a single object selected, any target other than the artboard is detected and reported as "Set Align To: Artboard." — **neither the margin offset nor the glyph-bounds correction is applied**, so nothing moves and any justification change is rolled back. The check runs only when an align moved nothing: the selection is nudged 4 pt and aligned again to see whether it comes back. An object already in the right place ends up exactly where it started.
- For a single object, the margin is applied by moving inward after the align command has snapped the object to the artboard edge. The offset is a fixed amount, so it stays exact with either preview or geometric bounds. A multiple selection is moved in one go by the distance from its measured bounds to the margin.
- Which of the four margins applies follows the edge being aligned to: Left for a left align, Right for a right align, Top for a top align and Bottom for a bottom align. The three centred alignments use the two opposing margins, shifting the centre by half their difference (with equal values on both sides that is the artboard centre).
- The four edge alignments and the arrow buttons **step outwards on each press**: a guide (the margin guide included), then the artboard edge, then the bleed. Stops with no value are skipped, and once out at the last one further presses leave the selection where it is. The check measures bounds the same way Preview Bounds and Align to Glyph Bounds do. The three centred alignments take no steps: one press goes to the centre inside the margin, or to the artboard centre with Option held. Option-click on an edge alignment likewise skips the steps and goes straight to the artboard edge.
- Align to Bleed draws no guide; it only adds one more stop to that sequence.
- With Align to Selection on, the align commands are not used: each object is measured and moved on its own. It therefore works whatever the Align panel's Align To setting is, and also with a selection spanning layers.
	- The reference is the bounds around all the selected objects. Moving left lines up each object's left edge with the left end of the whole; the diagonals line up both edges
	- Bounds are measured as Preview Bounds and Align to Glyph Bounds say (text is measured from an outlined duplicate)
	- Optical Adjustment works with the three centre buttons. Change Justification, Align to Bleed and Per Artboard are not used, so they are dimmed. Option-click has no effect
	- Guides are not redrawn after the align; the margin and divide guides are redrawn as before, such as when a field is committed
- With Per Artboard on, the selection is **bucketed by artboard** and each bucket is aligned or moved on its own. Within a bucket the objects are not grouped: the bounds around the bucket are measured and every object moves by the same distance, so they move as one block. The original selection is restored at the end. If one bucket fails, the run stops there and reports why.
- **The bleed value cannot be read from Illustrator.** The document's bleed setting is not exposed in the DOM — it appears on neither `Document` nor `Artboard`, and is not recorded in the XMP — so it has to be typed in.
- Preview Bounds and Align to Glyph Bounds are not read back from the preferences at startup, because reading preferences from a persistent palette is not reliable. The checkbox states are applied only for the duration of an align and **the previous preferences are restored afterwards**. Preview Bounds in particular is an application-wide setting, so running an align never leaves it changed.
- `app.redraw()` is called right after the preferences are written and right before they are restored, so the align command does not run against the old values.
- With a single object selected, Align to Glyph Bounds on, and a text object or a symbol, the result is not left to the align command: **after aligning, the glyph bounds are measured and any offset from the target is cancelled out**. Each text object is duplicated, converted with `createOutline()` and measured (the duplicate is then deleted) while everything else is measured with its ordinary bounds; the selection is then moved by the difference between the bounds enclosing it all and the artboard edge plus the margin. When the align command already honoured the setting the difference is 0, so nothing moves twice.
	- A multiple selection is measured this way from the start, so **glyph bounds also work for a multiple selection**.
	- **Symbol instances are measured this way too.** Illustrator's Align to Glyph Bounds has no effect on symbols, so the symbol is duplicated onto the layer, unlinked, and the type inside it is converted with `createOutline()` before the bounds are measured (the duplicate is then deleted and the selection restored). A symbol with no type inside falls back to its ordinary bounds.
	- Only top-level text objects and symbol instances are measured this way; text nested inside a group falls back to ordinary bounds.
	- Preview Bounds on measures the outline's `visibleBounds`, off measures its `geometricBounds`.
- A multiple selection is never grouped temporarily, so the stacking order, the layers and the structure of clipping groups stay as they were, and a selection spanning layers can be aligned and moved too.
- The duplicates and outlines made to measure glyphs are always deleted, even when something fails along the way (a duplicate of locked type is unlocked first).
- Running it with characters selected in threaded text targets every text object in that story.
- Justification is only changed for single-line text. Changing it on multi-line text would shift every line and alter the appearance significantly; area type wrapped onto two or more lines is excluded as well.
- The Change Justification and Optical Adjustment checkboxes are dimmed based on whether the selection is text, and Per Artboard based on whether the document has more than one artboard. Illustrator has no timer API, so the selection is re-read when the palette regains focus and when the mouse moves over it. If the selection has changed by then, the previous result is cleared from the status line.
- In a document with multiple artboards, the one overlapping the selection most becomes active. If the selection overlaps none, the artboard nearest to its center is used.
- The ↑↓←→ keys do exactly what pressing the matching move button does, and C / M / X do the same for the centring icons. B toggles the Align to Bleed checkbox and S the Align to Selection checkbox. **A focused field takes the keystroke first**, so typing a margin or a bleed never moves the selection by accident, and nothing is stolen while Command (Ctrl) is held.
- The outer buttons move the selection so that its edge on that side lands on a guide; with no guide it goes to the artboard edge. The margin fields themselves are not used. With Add Guides on, the first press stops at the margin guide, a second carries on to the artboard edge, and with Align to Bleed on a third reaches the bleed beyond it.
- The four diagonals work out both the horizontal and the vertical distance **from the bounds before anything moves**, then apply them in a single move. Moving one axis first would run the other axis's guide search from the new position.
- Only guides **inside the active artboard** are considered. Besides ruler guides, a rectangle (or any other shaped) guide contributes its two opposing edges — left and right for a horizontal move, top and bottom for a vertical one.
- **A guide that does not overlap the selection on the perpendicular axis is ignored**, because moving would never run into it. Moving left or right only considers vertical guides whose vertical extent overlaps the selection, and vice versa. Ruler guides extend beyond the artboard, so they always overlap. Edges that merely touch (zero overlap) do not count.
- A guide the edge already sits on is not used as a destination (anything within 0.001 pt counts as the same position). A hand-snapped edge and its guide can differ by about 1e-12, which would otherwise make the object pick its own position and never move.
- With no guide in the direction of travel the selection goes to the artboard edge — **except when it spans the guides entirely (the object is larger than the gap between them)**, in which case it snaps back to the nearest guide behind. This is what lets an object larger than the margin guide line up with the margin.
- A clipping group is measured by **the bounds of its mask path**. The bounds Illustrator's DOM reports for a clipping group cover the whole content and ignore the mask, which would otherwise send the arrow buttons to the wrong place (the three centred buttons already line up with the mask, because the align command does). A compound path mask is handled as well; with no mask found the ordinary bounds are used.
- The outer buttons measure bounds the same way as the centred ones (Preview Bounds / Align to Glyph Bounds; type is duplicated and outlined to measure it). They never write the preferences. A multiple selection is not grouped either; every object moves by the same distance.
- The guide is drawn on the "_guide" layer (created if missing; unlocked and shown) as a rectangle named `AiAlignToArtboard-margin`. Every redraw deletes the existing guide of that name first, so there is **always exactly one, on the active artboard**. Aligning on a different artboard moves the guide there.
- The guides are redrawn when Add Guides is toggled, when a margin or division field commits (Enter or focus loss), when the division mode or Artboard Edges is switched, and when an align runs. While stepping with ↑↓ only the dimming follows along, so Illustrator is not queried on every keypress.
- The guides **stay when the palette closes** (whether closed with Esc or rebuilt by re-running the script). To remove them, uncheck Add Guides, set the division to None, or uncheck Artboard Edges. A guide moved off the "_guide" layer is left alone.
- The selection kind, the ruler unit and the selection count come back in a single round trip. When Illustrator does not answer, or answers with an error, the dimming and the field units are left as they are rather than rewritten from an unreliable value.
- DOM work is delegated to the main engine over BridgeTalk; where BridgeTalk is unavailable it runs in the palette's own engine instead.
- Re-running the script closes the open palette and rebuilds it (this also prevents a second instance), so edited code can be applied by simply running it again.
- For a one-shot centering command see [CenterAlignAsGroup](CenterAlignAsGroup.md), or [VerticalCenterAlignAsGroup](VerticalCenterAlignAsGroup.md) for vertical centering only.

### Script info

- Version: v1.6.7

### Changelog

- v1.6.8 (2026-12-30) Fixed line-start adjustment possibly not working when the first character has no manual kerning
- v1.6.7 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.6.6 (2026-12-15) Fixed aligning and guides sometimes running on the old version's code after AiAlignToArtboardOld was used in the same session. The unit for margins and the other fields is now read reliably from Illustrator's ruler unit
- v1.6.5 (2026-12-15) When aligning per artboard fails partway, the original selection is now restored. Creating the guide layer now keeps the layer you were working on active
- v1.6.4 (2026-12-15) A multiple selection is no longer grouped temporarily when aligning or moving it (that packed the stacking order together and could change the structure of clipping groups); a selection spanning layers can now be aligned as well. Fixed the duplicates made to measure glyphs sometimes being left behind when something failed. Fixed Optical Adjustment resetting kerning set by hand at the start of a line to 0 (it now takes back only what it added)
- v1.6.3 (2026-12-12) With Align to Glyph Bounds on, type inside a group is now measured by its glyphs too. Aligning no longer measures the same symbol twice
- v1.6.2 (2026-12-12) Symbols inside a group are now measured by their visible edges too (by the glyphs with Align to Glyph Bounds on), the same as a symbol on its own
- v1.6.1 (2026-12-11) Symbols now align by their visible edges. They used to be measured by the symbol's own bounds, which take in the parts hidden by a clipping mask inside the symbol and, even with Preview Bounds off, the stroke width. Also fixed symbols made from nested layers: the type on the inner layers was not measured, so Align to Glyph Bounds put them off
- v1.6.0 (2026-12-09) Added Align to Selection to the options: aligns the selected objects to each other, ignoring guides and the artboard (S toggles it). The stepper buttons are no longer redrawn before the dialog appears (shared part updated)
- v1.5.4 (2026-12-03) Redrawing the guides no longer removes the guides drawn on other artboards (with Per Artboard off, only the guides on the current artboard are replaced)
- v1.5.3 (2026-12-03) Fixed the script name and version not showing at the bottom left
- v1.5.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.5.1 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.5.0 (2026-10-13) Option-clicking one of the eight direction buttons now centres the selection inside the margin first, then steps it in that direction
- v1.4.3 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.4.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.1 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.4.1 (2026-10-03): Number fields now show their unit inside the field; removed the units from the panel titles
- v1.4.0 (2026-10-03): With Per Artboard on, margin and divide guides are drawn on every artboard
- v1.4.0 (2026-10-03): Added Optical Adjustment to the options; centered point type is kerned at the start of each line to pull the glyphs toward the center
- v1.3.3 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.3.2 (20260929): Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.3.1 (20260928): Replaced the Link checkbox with a link icon
- v1.3.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.2.4 (2026-09-26) Renamed the file from `AiAlignToArtboard.jsx` to `AiAlignToArtboardPalette.jsx`.
- v1.2.2 (20260902)
	- Swap the behaviour of the three centred buttons: a plain click now centres inside the margin, and Option-click centres on the artboard
	- Turn Align to Bleed on by default

- v1.2.1 (20260901)
	- Rework the panels: Measurement Options and Destination are merged into Options, Margin Guide becomes Margin, and Division Guides becomes Division & Edge Guides
	- Drop Keep Guides — the guides now always stay when the palette closes
	- Drop the bleed field; the amount comes from `BLEED_MM` at the top of the script (3 mm by default)
	- Remember where the palette was closed and reopen it there
	- Move Extension below Artboard Edges and give it a starting value per ruler unit (10 for mm, 20 for px, …)
	- Show the division unit in the panel title instead of beside each field
	- Rename Rows / Columns fields and Align per Artboard to Per Artboard
	- Report "Moved." for the outer buttons and settle on "artboard edge" throughout
	- Add tooltips to the Margin and Division & Edge Guides panels, and correct the ones that no longer matched
- v1.2.0 (20260901)
	- Add a Division Guides panel: None / Cross / Custom, with rows, columns, gutters and an extension
	- Add Artboard Edges, drawing guides on the four edges of the artboard
	- Fold every button into the 3×3 grid: drop the row of seven align icons, put Align Center on Both Axes in the middle and Horizontal / Vertical Center below it
	- Give the eight outer buttons the bleed stop, Change Justification, and the temporary grouping of a multiple selection
	- Option-click on the three centred buttons now centres inside the margin
	- Redraw the icons: no more arrows — every icon is a rule at the destination edge with the object pushed against it
	- Dim the four margin fields and Link while Add Guides is off
	- Fix a path that failed to become a guide being left behind as a filled object
	- Fix the stored settings being overwritten with defaults by controls that did not exist yet while the palette was being built
- v1.1.0 (20260901)
	- Add four diagonal arrow buttons (top left, top right, bottom left, bottom right) for eight directions in a 3×3 grid
	- Step the destination outwards on each press: margin, then the artboard edge, then the bleed
	- Split the margin into top/bottom/left/right fields (laid out in a cross, Link in the middle) and use the margin for the edge being aligned to
	- Add an Align to Bleed option (mm field, 3 by default)
	- Add an Align per Artboard option
	- Add keyboard shortcuts: ↑↓←→ for the move buttons, C / M / X for the centring icons, B to toggle Align to Bleed
	- Rework the panels into Measurement Options (how bounds are measured) and Align Options (bleed and per-artboard), with Margin Guide moved to the full width of the bottom row and its unit in the panel title
	- Fix Align to Glyph Bounds having no effect on symbol instances (duplicate, break the link, and measure the type inside as outlines)
	- Fix the arrow buttons moving a clipping group by its unclipped bounds instead of its mask path
- v1.0.3 (20260901) : Add four arrow buttons that move the selection to a guide or the artboard edge; lay the palette out in two columns (arrow buttons on the left, Margin Guide and Options on the right); rename the panel to Margin Guide and the checkbox to Add Guides, and retitle the palette "Align to Guides or Artboard Edges"
- v1.0.0 (20260824) : Add "Use the margin", Show Guides and Keep Guides (the guide is deleted when the palette closes unless Keep Guides is on); align to glyph bounds by measuring the outlined glyphs, which also makes it work on a multiple selection; detect and refuse an align target other than the artboard; restore the preferences after aligning; fix decimals being impossible to type in the margin field
- v1.0.0 (20260823) : Initial release
