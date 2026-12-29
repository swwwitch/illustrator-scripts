# Generate construction lines and clear space for a logo

[![Direct](https://img.shields.io/badge/Direct%20Link-LogoGridMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/LogoGridMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LogoGridMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Generates construction lines and clear space for a logo, based on the visibleBounds of the selection.

The script is aimed at extracting a grid structure from letterforms.

Lines that coincide with the selection bounds are emphasized with a heavier stroke.

### Features

- Horizontal lines: horizontal stretch, extra lines above and below, extension to the left. Line detection as none / automatic / horizontal segments / even division
- Vertical lines: vertical stretch, extra lines left and right, vertical division, extension upward. Vertical and diagonal elements can be extracted
- Shared settings and clear space: a unit is defined from the division count and used to build the clear space; layer name, stroke weight, guides and grouping are configurable
- Presets: 1x1 / auto / element / element+ / left / up-3 / clear space

### Usage

1. Select the logo, or whatever the construction should be based on.
2. Run the script.
3. Pick a preset, or set the options individually, and run it.

### Notes

- Turning on clear space disables the horizontal and vertical line panels entirely; stroke weight and guides are then disabled and grouping is forced on.
- The current UI state can be exported as JSON in an array-paste form.

### Article

https://note.com/dtp_tranist/n/n95a285784495 (Japanese)

### Update History

- v1.5.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.5.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.5.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.5.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.5.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.5.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.5.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.5.5 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.5.4 (2026-09-30) Fixed an error when running with characters selected by the Type tool
- v1.5.3 (2026-09-29) Dialog opacity changed to 98%
- v1.5.2 (2026-09-28) The button row is now built with the shared part. Clip groups are now measured by their mask
- v1.5.1 (2026-09-28) The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.5.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.4.4 (2026-09-23) Rebuilt the auto line detection for more accurate baseline, mean line and descender. Fixed the baseline landing mid-letter when the text has no descenders, the ascender and mean line being pulled by accents, dots and quotation marks, and the baseline floating on small text
- v1.4.2 (2026-09-17) Preview is now on by default. Reorganized the internal naming and functions, and added tooltips. Fixed Highlight Bounds being missed because of rounding, the target layer being left behind on Cancel, and the conversion of stroke widths given in H/Q
- v1.4.1 (2026-04-10)
