# Lay a rectangle behind text or objects

[![Direct](https://img.shields.io/badge/Direct%20Link-AddRectangleBackdrop.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/AddRectangleBackdrop.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddRectangleBackdrop.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Lays a rectangle behind the selected text or objects. It can also be rounded, pill-shaped or square.

This is [Lay a shape behind text or objects](AddBackdrop.md) (AddBackdrop) without the circle, superellipse, Scale and Opacity, leaving rectangles only.

### Features

- Margins (vertical / horizontal), a square option, rounded corners and a pill shape
- Fill or stroke, and color (text color / black / white / CMYK)
- Groups the backdrop with the text, or knocks the text out with Exclude
- Text is centered vertically on its baseline-to-cap-height range, so descenders (g, y, …) do not shift it
- Live preview while the dialog is open; OK commits everything as a single undo step
- Settings are remembered until Illustrator quits

### Usage

1. Select the text or objects to put a backdrop behind.
2. Run the script.
3. Set the options, check the preview, and click OK.

**How the target is chosen**

- If the selection contains text, the first text frame (including one inside a group) is the target.
- Otherwise, the bounds of the whole selection are used. Text Color is unavailable in that case.

**Size and position**

- The width and size come from the glyph outlines of the text, as if it were outlined.
- The vertical center is the middle of the baseline-to-cap-height range, measured with Latin letters replaced by "H". Vertical text and Japanese-only text use the center of the glyph outlines.

**Replacing an existing backdrop**

With either of these selections, the script treats the shape as the existing backdrop; on OK, the old shape is removed and replaced with the new rectangle.

- A single group containing the text and a shape
- The text (or a group) selected together with a shape

### Options

| Option | What it does |
| --- | --- |
| Margin: Vertical / Horizontal | Space added above/below and left/right of the base bounds. Defaults to a quarter of the short side on first use |
| Margin: Link (link icon) | Uses the vertical value for the horizontal margin too |
| Margin: Square | Makes a square whose side is the padded long side |
| Rounded Corners | Corner radius, applied with the Round Corners live effect. Defaults to a fifth of the short side on first use |
| Pill Shape | Uses half the height as the radius so both ends become semicircles |
| Group with Text | Groups the backdrop with the target |
| Exclude | Knocks the text out with Live Pathfinder Exclude. Also turns on grouping and Text Color. Unavailable for strokes. Not shown in the preview; applied when you click OK |
| Offset: X / Y | Nudges the shape, in ruler units |
| Fill & Stroke | Fill or stroke the shape; set the weight for a stroke |
| Color | Text Color / Black / White / CMYK |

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

- v1.0.0 (2026-11-29) New script: AddBackdrop v1.7.13 without the circle, superellipse, Scale and Opacity, leaving rectangles only
