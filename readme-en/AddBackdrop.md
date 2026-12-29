# Lay a shape behind text or objects

[![Direct](https://img.shields.io/badge/Direct%20Link-AddBackdrop.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/AddBackdrop.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddBackdrop.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Lays a circle, superellipse or rectangle behind the selected text or objects. Rectangles can also be rounded, pill-shaped or square.

Presets pick common looks, such as a stroke, a light fill or white text on a text-color fill, in one click. The text height can exclude or include descenders (the parts of g, y, … below the baseline) or use the em box (the font size), so text in the same style gets a shape of the same height whatever the letters.

<img alt="The Add Backdrop dialog" src="../png/ss-990-1102-144-20260923-190826.png" width="50%" />

### Features

- Shapes: ellipse (circle or superellipse) and rectangle, switched with a preset or the E / S / R keys
- One-click preset buttons for common looks (stroke, light text-color fill, text-color fill with white text, or a text-color stroke with a light fill × rectangle, rounded corners, pill or circle: sixteen in all)
- Rectangles take margins, a square option, rounded corners and a pill shape
- Fill, stroke or both, and color (text color with a tint / black / white / custom)
- Groups the backdrop with the text, knocks the text out with Exclude, or turns the text white
- The text height is Exclude Descenders (baseline to cap height), Include Descenders (descender to cap height) or Em Box (the font size), picked automatically from the selected text
- With two or more texts selected, apply to each text or to them as a group (squares and ellipses can be matched in size)
- Live preview while the dialog is open; OK commits everything as a single undo step
- Settings are remembered until Illustrator quits

### Usage

1. Select the text or objects to put a backdrop behind.
2. Run the script.
3. Choose a preset and set the options, check the preview, and click OK.

**How the target is chosen**

- If the selection contains text, the text frames (including ones inside groups) are the target.
- With two or more texts selected, Multiple Texts chooses between Apply to Each (a backdrop for each text) and Apply as Group (one backdrop around all of them).
- Otherwise, the bounds of the whole selection are used. Single Character, Text Color and White Text are unavailable in that case.

**Size and position**

- The width comes from the glyph outlines of the text, as if it were outlined.
- The height is measured with Latin letters replaced: Exclude Descenders replaces them all with "H" (baseline to cap height); Include Descenders uses "H" and "y" (descender to cap height).
- Em Box runs from the top of the first line's em box to the bottom of the last line's, so Japanese text and symbols also get the same height whatever the characters.
- Vertical text, text without Latin letters (type on a path for Em Box), and area text that rewraps when replaced use the glyph outlines.

**Replacing an existing backdrop**

With any of these selections, the script treats the shape as the existing backdrop and reads its type (ellipse or rectangle). On OK, the old shape is removed and replaced.

- A single group containing the text and a shape
- Several groups, each containing text and a shape (each group's shape is replaced; Multiple Texts chooses between remaking each one and combining them into one)
- The text (or a group) selected together with a shape

When replacing, if the text is white and the backdrop is colored (made with White Text), the backdrop's color is treated as the text color, so Text Color and the stroke use that color instead of white. With White Text off, the text is also turned back to that color (white text would otherwise vanish).

### Options

| Option | What it does |
| --- | --- |
| Shape | Ellipse / Rectangle, switched with a preset (the rightmost column is an ellipse, the others rectangles) or the E / R keys; there are no separate shape buttons. For an ellipse, choose Circle (default) or Superellipse in the Ellipse panel under Scale (S key for Superellipse). For a superellipse, the slider below adjusts its roundness (exponent 2–5, default 2.5). Match Sizes makes every circle match the largest one when making one for each of several texts (Apply to Each) |
| Presets | The preset that matches the current values exactly gets a blue frame, and the column of the current shape (rectangle / rounded corners / pill / circle) a darker frame. Each button switches to a rectangle (a circle in the rightmost column) and sets fill or stroke, color, rounded corners / pill shape and White Text at once (Exclude is turned off; margins, stroke weight, offset and so on stay as they are). Four rows of four: from the top, stroke (text color) / 30% text-color fill / text-color fill with white text / text-color stroke with a 30% text-color fill; from the left, rectangle / rounded corners / pill / circle |
| Multiple Texts | With two or more texts selected, choose Apply to Each or Apply as Group. A group backdrop goes behind the backmost text, and Group with Text groups all the texts |
| Scale: Scale | Size of the shape relative to the base bounds, in percent. Defaults to 90%. The Scale panel appears only for circles and superellipses; for rectangles the whole panel is removed (scale 100%) |
| Scale: Single Character | Makes a circle whose diameter is 1.5 times the font size, centered on the em box. Turned on automatically for text with a single non-space character. Not used with Apply as Group |
| Text Height | Exclude Descenders: the height runs from the baseline to the cap height. Include Descenders: from the descender to the cap height. Em Box: from the top to the bottom of the em box (the font size). Include Descenders is picked automatically when the selected text has g, j, p, q, y or the like, Exclude Descenders when it has other Latin letters only, and Em Box when it has no Latin letters. Unavailable without text |
| Offset: X / Y | Nudges the shape, in ruler units |
| Margin: Vertical / Horizontal | Space added above/below and left/right of the base bounds. Defaults to a quarter of the short side on first use. Not used for ellipses |
| Margin: Link (link icon) | Uses the vertical value for the horizontal margin too |
| Margin: Square | Makes a square whose side is the padded long side |
| Margin: Match Sizes | When making a square for each of several texts (Apply to Each), matches every square to the largest one. Available only when Square is on |
| Rounded Corners | Turn on Round Corners to round the corners; the field sets the radius, applied with the Round Corners live effect. Defaults to a fifth of the short side on first use |
| Pill Shape | Uses half the height as the radius so both ends become semicircles |
| Fill & Stroke | Fill and Stroke checkboxes; both can be on (at least one always is). Set the weight for a stroke. With both on, the fill uses the color setting and the stroke uses the text color. Stroke alone switches the color to Text Color |
| Color | Text Color / Black / White / Custom. Click the swatch next to Custom to choose a color in Illustrator's standard color picker (picking one selects Custom) |
| Text Color Tint | The field to the right of Text Color. Tint of the text color, in percent. 100% matches the text; lower values are lighter (CMYK, gray and spot colors are scaled; RGB is blended toward white) |
| White Text | On OK, changes the text color of the target text to white. The preview shows a whitened copy. Unavailable without text |
| Group with Text | Groups the backdrop with the target |
| Exclude | Knocks the text out with Live Pathfinder Exclude. Also turns on grouping and Text Color. Unavailable without a fill. Not shown in the preview; applied when you click OK |

The Margin and Rounded Corners panels (including Square, Match Sizes and Pill Shape) appear only for rectangles, and the Scale and Ellipse panels only for ellipses. Panels that do not apply are removed, taking their space with them.

The Show Transparency Grid button toggles the transparency grid, handy for checking a white backdrop.

**Keys**

| Key | Action |
| --- | --- |
| E / S / R | Switch to ellipse / superellipse / rectangle |
| Up / Down | To the next whole number (1.5 → 2) |
| Shift + Up / Down | To the next multiple of 10 (232 → 240) |
| Option + Up / Down | ±0.1 (whole numbers only in Text Color Tint) |

The stepper buttons (∧∨) to the left of each number field work the same way with a click, Shift-click, or Option-click.

### Notes

- On commit, a circle is converted to a live shape with Convert to Shape, a rectangle becomes a compound shape via Live Pathfinder Add, and a superellipse stays an 8-point path.
- The preview relies on Illustrator's undo history.

### Article

https://note.com/dtp_tranist/n/nc380e26127e8

### Update History

- v2.2.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v2.2.3 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)
- v2.2.2 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v2.2.1 (2026-12-05) Fixed the Em Box height for characters with a vertical scale (the em box scales about its center). Changed the article URL
- v2.2.0 (2026-12-05) Added Em Box to Text Height (the height runs from the top to the bottom of the em box; picked automatically for text without Latin letters). Single Character now centers the circle on the em box (it was off for area text, which used the top of the frame)
- v2.1.1 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v2.1.0 (2026-11-30) Added Match Sizes to the Ellipse panel (when making a circle for each of several texts with Apply to Each, every circle matches the largest one)
- v2.0.4 (2026-11-30) Remaking a group of white text and a colored backdrop with White Text off (for example with a stroke preset) now turns the text back to the backdrop's color (it used to stay white and vanish)
- v2.0.3 (2026-11-30) When a group of white text and a colored backdrop (made with White Text) is selected, the backdrop's color is now treated as the text color (it used to be taken as white, giving a white backdrop)
- v2.0.2 (2026-11-30) The third row of presets (white text) now fills with the text color instead of black
- v2.0.1 (2026-11-30) The dialog title is now "Backdrop Maker (Add Backdrop)". Updated the Single Character and Text Color tooltips to match the current behavior. Internal cleanup (merged duplicates, split long functions, clearer names)
- v2.0.0 (2026-11-30) Merged AddRectangleBackdrop: added presets (sixteen, four rows of four: rectangle / rounded corners / pill / circle), Fill and Stroke checkboxes (with both on, the stroke takes the text color), Text Color Tint, Custom color with a swatch that opens the standard color picker (the four CMYK fields are gone), White Text and Match Sizes. The shape buttons at the top are gone: the shape is switched with presets and the E / S / R keys, with Circle or Superellipse chosen in the Ellipse panel under Scale. Presets now show the selected one (blue frame) and the current shape's column (darker frame). The Scale and Ellipse panels no longer appear for rectangles, nor the Margin and Rounded Corners panels for ellipses (their space is closed up). Black and White are now labeled 黒 and 白 in Japanese. The Text Color tint field now sits on the Text Color row. Added a slider for the superellipse's roundness. Ellipses no longer include the margins in their size (the diameter used to be based on the padded bounds). X and Y of Offset are now stacked and the panels were rearranged. A square's side is now the padded long side instead of the circle's diameter. Removed Opacity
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
