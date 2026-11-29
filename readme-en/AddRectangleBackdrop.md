# Lay a rectangle behind text or objects

[![Direct](https://img.shields.io/badge/Direct%20Link-AddRectangleBackdrop.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/AddRectangleBackdrop.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddRectangleBackdrop.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Lays a rectangle behind the selected text or objects. It can also be rounded, pill-shaped or square.

The text height can exclude or include descenders (the parts of g, y, … below the baseline). Whatever the letters, text in the same style gets a rectangle of the same height.

This is [Lay a shape behind text or objects](AddBackdrop.md) (AddBackdrop) without the circle, superellipse, Scale and Opacity, leaving rectangles only.

### Features

- One-click preset buttons for common looks (stroke, gray fill or black fill with white text × rectangle, rounded corners or pill: nine in all)
- Margins (vertical / horizontal), a square option, rounded corners and a pill shape
- Fill or stroke, and color (text color / black / white / CMYK)
- Groups the backdrop with the text, or knocks the text out with Exclude
- The text height is either Exclude Descenders (baseline to cap height) or Include Descenders (descender to cap height), picked automatically from the selected text, so it stays the same whatever the letters (lowercase, g, y, …)
- With two or more texts selected, apply to each text or to them as a group
- Live preview while the dialog is open; OK commits everything as a single undo step
- Settings are remembered until Illustrator quits

### Usage

1. Select the text or objects to put a backdrop behind.
2. Run the script.
3. Set the options, check the preview, and click OK.

**How the target is chosen**

- If the selection contains text, the text frames (including ones inside groups) are the target.
- With two or more texts selected, Multiple Texts chooses between Apply to Each (a backdrop for each text) and Apply as Group (one backdrop around all of them).
- Otherwise, the bounds of the whole selection are used. Text Color is unavailable in that case.

**Size and position**

- The width comes from the glyph outlines of the text, as if it were outlined.
- The height is measured with Latin letters replaced: Exclude Descenders replaces them all with "H" (baseline to cap height); Include Descenders uses "H" and "y" (descender to cap height).
- Vertical text, text without Latin letters, and area text that rewraps when replaced use the glyph outlines.

**Replacing an existing backdrop**

With either of these selections, the script treats the shape as the existing backdrop; on OK, the old shape is removed and replaced with the new rectangle.

- A single group containing the text and a shape
- Several groups, each containing text and a shape (each group's shape is replaced; Multiple Texts chooses between remaking each one and combining them into one)
- The text (or a group) selected together with a shape

### Options

| Option | What it does |
| --- | --- |
| Presets | Each button sets fill or stroke, color, rounded corners / pill shape and White Text at once (Exclude is turned off; margins, stroke weight, offset and so on stay as they are). Three rows of three: from the top, stroke (text color) / gray fill (CMYK K40%) / black fill with white text; from the left, rectangle / rounded corners / pill |
| Text Height | Exclude Descenders: the height runs from the baseline to the cap height. Include Descenders: from the descender to the cap height. Include Descenders is picked automatically when the selected text has g, j, p, q, y or the like, Exclude Descenders otherwise. Unavailable without text |
| Multiple Texts | With two or more texts selected, choose Apply to Each or Apply as Group. A group backdrop goes behind the backmost text, and Group with Text groups all the texts |
| Margin: Vertical / Horizontal | Space added above/below and left/right of the base bounds. Defaults to a quarter of the short side on first use |
| Margin: Link (link icon) | Uses the vertical value for the horizontal margin too |
| Margin: Square | Makes a square whose side is the padded long side |
| Margin: Match Sizes | When making a square for each of several texts (Apply to Each), matches every square to the largest one. Available only when Square is on |
| Rounded Corners | Turn on Round Corners to round the corners; the field sets the radius, applied with the Round Corners live effect. Defaults to a fifth of the short side on first use |
| Pill Shape | Uses half the height as the radius so both ends become semicircles |
| Group with Text | Groups the backdrop with the target |
| Exclude | Knocks the text out with Live Pathfinder Exclude. Also turns on grouping and Text Color. Unavailable for strokes. Not shown in the preview; applied when you click OK |
| Offset: X / Y | Nudges the shape, in ruler units |
| Fill & Stroke | Fill or stroke the shape; set the weight for a stroke. Choosing Stroke switches the color to Text Color |
| Color | Text Color / Black / White / CMYK |
| White Text | On OK, changes the text color of the target text to white. The preview shows a whitened copy. Unavailable without text |

The Show Transparency Grid button toggles the transparency grid, handy for checking a white backdrop.

**Keys**

| Key | Action |
| --- | --- |
| Up / Down | To the next whole number (1.5 → 2) |
| Shift + Up / Down | To the next multiple of 10 (232 → 240) |
| Option + Up / Down | ±0.1 (whole numbers only in the CMYK fields) |

The stepper buttons (∧∨) to the left of each number field work the same way with a click, Shift-click, or Option-click.

### Notes

- On commit, the rectangle becomes a compound shape via Live Pathfinder Add.
- The preview relies on Illustrator's undo history.
- For a circle or superellipse backdrop, use [AddBackdrop](AddBackdrop.md).

### Update History

- v1.5.0 (2026-11-30) Added Match Sizes under Square (when making a square for each of several texts with Apply to Each, every square matches the largest one)
- v1.4.0 (2026-11-30) Running with several text-and-backdrop groups selected now replaces each group's backdrop (the old shapes used to remain, doubling up)
- v1.3.0 (2026-11-29) Added nine presets at the top of the right column in three rows of three (stroke, gray fill or black fill with white text × rectangle, rounded corners or pill). Choosing Stroke now switches the color to Text Color. Added White Text under Color
- v1.2.1 (2026-11-29) With Pill Shape on, the Round Corners checkbox is now dimmed along with its field
- v1.2.0 (2026-11-29) Include Descenders is now picked automatically when the selected text has g, j, p, q, y or the like. Added Multiple Texts (Apply to Each / Apply as Group) for two or more selected texts. The rounded-corner checkbox now has a Round Corners label, and the corner radius no longer accepts negative values
- v1.1.0 (2026-11-29) Added Exclude Descenders / Include Descenders under Text Height. The text height is now the measured range itself (it used to set only the center, keeping the glyph height)
- v1.0.0 (2026-11-29) New script: AddBackdrop v1.7.13 without the circle, superellipse, Scale and Opacity, leaving rectangles only
