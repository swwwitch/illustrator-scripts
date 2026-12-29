# Scatter confetti across the selected area

[![Direct](https://img.shields.io/badge/Direct%20Link-ConfettiMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/ConfettiMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ConfettiMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Scatters confetti across the selected object, or across the active artboard when nothing is selected. Shape, count, distribution and randomness are tuned against a live preview in the dialog, and OK commits the result onto a `Confetti` layer.

### Features

- Pick any combination of shapes: circle, rectangle, square, triangle, star, sparkle A, sparkle B, heart, ribbon and symbol
- Three distributions — uniform, top to bottom, and radial outward — each with an adjustable strength
- Randomize size, opacity, skew and rotation, with a slider for each amount
- Mask option that clips the confetti to the shape of the selected object
- Margin option that expands the generation area outward
- Live preview in the dialog, plus a slider for the canvas zoom
- OK commits the result onto a `Confetti` layer
- Japanese / English UI

### Usage

1. Select the object that defines the area to scatter over (leave everything deselected to use the artboard).
2. Run the script.
3. Choose the shape and amount, check the preview, and click OK.

### Options

**Basic**

| Item | Description |
| --- | --- |
| Base Size | Reference size of a single piece of confetti |
| Count | Number of pieces to generate (10–500) |
| Mask | Clip the confetti to the shape of the selected object |
| Margin | How far the generation area extends outward; the upper bound is derived from the target size |
| Distribution | Uniform, top to bottom, or radial outward. Strength controls how strong the bias is |

**Shapes**

Each piece picks randomly from the shapes you check.

- **Option (Alt) + click**: turn on only that shape
- **Cmd + Option (Alt) + click**: turn off only that shape

Soloing circle, sparkle B or heart with Option + click also turns rotation (and skew) off, so the outline stays readable.

**Randomize**

| Item | Description |
| --- | --- |
| Size | Variation around the base size (100 keeps it fixed, 300 allows up to ±150%) |
| Opacity | The further right the slider goes, the more faded pieces appear |
| Skew | Maximum shear angle about the center (0–45°) |
| Rotation | Maximum random rotation (0–360°) |

### Notes

- Turning Margin on switches Mask off automatically; the two are mutually exclusive.
- Mask is unavailable when a text frame is selected, and when the artboard is used as the target.
- Symbol can only be chosen when the document already contains symbols.
- The output is committed exactly as the preview shows it — nothing is regenerated on OK.
- With Mask off the result is collected into a single group; with Mask on it is emitted as a clipping group.

### Article (Japanese)

https://note.com/dtp_tranist/n/n5a41fb524a5a

### Update History

- v1.7.20 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.19 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.18 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.17 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.16 (2026-10-19) Fixed a plain group being masked by only its first path (the group is now united into one mask, falling back to its bounding rectangle). Confetti is now centered on the generated point, so it no longer leans toward the lower right. Size randomness now starts at 150 (100 produced no variation). Fixed errors piling up in the console while dragging sliders, a symbol instance left on the active layer when symbol creation failed, an empty layer and group left behind when OK was clicked with every shape off, and earlier output being selected when masking was on. Output now works when the Confetti layer is locked or hidden. The Margin tooltip now matches the actual behavior
- v1.7.15 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.7.14 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.13 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.7.12 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.7.11 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.7.10 (2026-09-30) Dropped the script's own rightward shift of the dialog on first open. Button rows with only right-side buttons are now centered
- v1.7.9 (2026-09-30) Fixed an error when running with characters selected by the Type tool
- v1.7.8 (2026-09-29) Dialog opacity changed to 98%
- v1.7.7 (2026-09-28) The button row is now built with the shared part. Clip groups are now measured by their mask (text masks included)
- v1.7.6 (2026-09-28) The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.4 (2026-09-03) Internal cleanup (naming, structure, table-driven shape selection) that made the preview lighter. Fixed the preview not refreshing when Margin was switched off
- v1.7.3 (2026-03-11)
- Initial release (2026-02-16)
