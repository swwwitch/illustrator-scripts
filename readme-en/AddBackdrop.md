# Lay a shape behind text or objects

[![Direct](https://img.shields.io/badge/Direct%20Link-AddBackdrop.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/AddBackdrop.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddBackdrop.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Lays a circle, superellipse or rectangle behind the selected text or objects.

The shape is sized from the visual bounds of the text as if it were outlined. When an existing backdrop is selected too, the script reads its shape and replaces it.

<img alt="The Add Backdrop dialog" src="../png/ss-990-1102-144-20260923-190826.png" width="50%" />

### Features

- Three shapes: circle, superellipse and rectangle (also switchable with the E / S / R keys)
- The text height either excludes or includes descenders (picked automatically from the selected text)
- With two or more texts selected, apply to each text or to them as a group
- Rectangles take margins, a square option, rounded corners and a pill shape
- Fill or stroke, color (text color / black / white / CMYK) and opacity
- Groups the backdrop with the text, or knocks the text out with Exclude
- Live preview while the dialog is open; OK commits everything as a single undo step
- Settings are remembered until Illustrator quits

### Usage

1. Select the text or objects to put a backdrop behind.
2. Run the script.
3. Set the shape and options, check the preview, and click OK.

**How the target is chosen**

- If the selection contains text, the text frames (including ones inside groups) are the target.
- With two or more texts selected, Multiple Texts chooses between Apply to Each (a backdrop for each text) and Apply as Group (one backdrop around all of them).
- Otherwise, the bounds of the whole selection are used. Single Character and Text Color are unavailable in that case.

**Replacing an existing backdrop**

With either of these selections, the script treats the shape as the existing backdrop and reflects its type in the shape buttons. On OK, the old shape is removed and replaced.

- A single group containing the text and a shape
- Several groups, each containing text and a shape (each group's shape is replaced; Multiple Texts chooses between remaking each one and combining them into one)
- The text (or a group) selected together with a shape

### Options

| Option | What it does |
| --- | --- |
| Scale: Scale | Size of the shape relative to the base bounds, in percent. Defaults to 90%. Fixed at 100% for rectangles (except squares) |
| Scale: Single Character | Draws a circle whose diameter is 1.5 times the font size. Turned on automatically for text with a single non-space character. Not used with Apply as Group |
| Text Height | Exclude Descenders: the height runs from the baseline to the cap height. Include Descenders: from the descender to the cap height. Include Descenders is picked automatically when the selected text has g, j, p, q, y or the like, Exclude Descenders otherwise. Unavailable without text |
| Multiple Texts | With two or more texts selected, choose Apply to Each or Apply as Group. A group backdrop goes behind the backmost text, and Group with Text groups all the texts |
| Margin: Vertical / Horizontal | Space added above/below and left/right of the base bounds. Defaults to a quarter of the short side on first use |
| Margin: Link (link icon) | Uses the vertical value for the horizontal margin too |
| Margin: Square | Makes a square whose side equals the circle's diameter |
| Rounded Corners | Turn on Round Corners to round the corners; the field sets the radius, applied with the Round Corners live effect. Defaults to a fifth of the short side on first use |
| Pill Shape | Uses half the height as the radius so both ends become semicircles |
| Group with Text | Groups the backdrop with the target |
| Exclude | Knocks the text out with Live Pathfinder Exclude. Also turns on grouping and Text Color. Unavailable for strokes. Not shown in the preview; applied when you click OK |
| Offset: X / Y | Nudges the shape, in ruler units |
| Fill & Stroke | Fill or stroke the shape; set the weight for a stroke |
| Color | Text Color / Black / White / CMYK |
| Opacity | When on, sets the opacity of the shape. A slider also changes it; Shift-drag moves in steps of 10% |

Margins, Square, Rounded Corners and Pill Shape apply to rectangles only.

The Show Transparency Grid button toggles the transparency grid, handy for checking a white backdrop.

**Keys**

| Key | Action |
| --- | --- |
| E / S / R | Switch to circle / superellipse / rectangle |
| Up / Down | To the next whole number (1.5 → 2) |
| Shift + Up / Down | To the next multiple of 10 (232 → 240) |
| Option + Up / Down | ±0.1 (whole numbers only in the CMYK fields) |

The stepper buttons (∧∨) to the left of each number field work the same way with a click, Shift-click, or Option-click.

### Notes

- On commit, a circle is converted to a live shape with Convert to Shape, a rectangle becomes a compound shape via Live Pathfinder Add, and a superellipse stays an 8-point path.
- The preview relies on Illustrator's undo history.

### Article

https://note.com/dtp_tranist/n/na8af4a7016ad

### Update History

- v1.9.0 (2026-11-30) Running with several text-and-backdrop groups selected now replaces each group's backdrop (the old shapes used to remain, doubling up)
- v1.8.1 (2026-11-29) With Pill Shape on, the Round Corners checkbox is now dimmed along with its field
- v1.8.0 (2026-11-29) Added Text Height (Exclude Descenders / Include Descenders); the height is now the range measured with Latin letters replaced. Include Descenders is picked automatically when the selected text has g, j, p, q, y or the like. Added Multiple Texts (Apply to Each / Apply as Group) for two or more selected texts. The rounded-corner checkbox now has a Round Corners label, and the corner radius no longer accepts negative values
- v1.7.13 (2026-11-29) Text is now centered vertically on the baseline-to-cap-height range, measured with Latin letters replaced by "H", so descenders and ascenders (g, y, …) no longer shift the shape up or down (vertical text and Japanese-only text work as before)
- v1.7.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.10 (2026-10-23): Fixed text and other objects on the canvas sometimes disappearing while the dialog was open (the preview no longer rolls back with Undo). Margins, corner radius, offset and stroke weight now use the unit shown in the field (such as mm); they were treated as points before. Added an opacity slider (Shift-drag in steps of 10%). Arranged the CMYK fields in two rows of two to narrow the dialog. Committed expressions and out-of-range values now update the preview too, and non-numeric input reverts to the previous value. Labels and tooltips adjusted
- v1.7.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.8 (2026-10-03): Units now appear inside the number fields; removed the unit from the panel title and beside the fields
- v1.7.7 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.7.6 (2026-10-01): Aligned the button row with the standard form (no visible change). Unified the window and panel margins and spacing with the shared layout part
- v1.7.5 (2026-09-30): Dropped the script's own rightward shift of the dialog on first open
- v1.7.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.7.3 (2026-09-29): Dialog opacity changed to 98%
- v1.7.2 (2026-09-28): Clip groups are now measured by their mask
- v1.7.2 (2026-09-28): Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.7.2 (2026-09-28): The button row is now built with the shared part
- v1.7.2 (2026-09-28): In Japanese, error messages now use a full-width colon
- v1.7.1 (2026-09-28): Replaced the Link checkbox with a link icon
- v1.7.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.6.4 (2026-09-23): Revised UI wording (title, panel names, label colons, tooltips); split the button row and added a Show Transparency Grid button
- v1.6.3 (2026-09-23): Fixed typed stroke weight and CMYK values not being clamped, the previous corner radius not being restored when rounding was on, and the message shown with no document open. Internal cleanup
- v1.6.1 (2026-03-26)
