# Set the selected paths to a solid black stroke

[![Direct](https://img.shields.io/badge/Direct%20Link-SetBlackStroke.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/SetBlackStroke.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SetBlackStroke.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Removes the fill of the selected paths and gives them a solid black stroke.
- The stroke weight follows the Keyboard Increment preference.
- Paths inside groups, compound paths and clip groups are processed as well.

### Features

- Stroke color: black (K100 in CMYK documents, R0 G0 B0 in RGB documents)
- Stroke type: solid (dashes are removed)
- Cap: Butt Cap
- Corner: Miter Join
- Opacity: 100%

The Keyboard Increment maps to the stroke weight as follows.

- 0.1 mm → 0.25 mm
- 1 px → 1 px
- 10 px → 2 px
- Any other value → 0.25 pt

### Usage

1. Select the target paths (groups are fine)
2. Run the script

### Options

- Change the pairs of Keyboard Increment and stroke weight in `KEY_INCREMENT_STROKE_WIDTHS` in the User Settings block at the top of the script.
- Change the weight used when no pair matches in `DEFAULT_STROKE_WIDTH`.

### Notes

- Text, symbols and placed images are not changed.
- Locked or hidden objects and clipping masks are not changed.
- Shows an alert and stops when no document is open, nothing is selected, or no path can take a stroke.

### Update History

- v1.0.1 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (2026-12-24) Initial version
