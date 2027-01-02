# Draw a laurel wreath

[![Direct](https://img.shields.io/badge/Direct%20Link-LaurelWreathMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/LaurelWreathMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LaurelWreathMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Draws a laurel wreath for award marks and emblems against a live preview. Adjust how the branches open and the number and shape of the leaves with numeric values.

### Main Features

- Set the spacing of the branches, their range, and the number, size and angle of the leaves
- Set Spacing to 0 for a round wreath
- Leave out the stem line and draw only the leaves
- Choose the color in the Color Picker (gold by default)
- Settings are kept for next time, and Reset restores the defaults

### How to Use

1. Select an object at the place for the wreath, if needed
2. Run the script and adjust the branch, leaves and color while watching the preview
3. Click OK

### Options

The dialog box has the following items.

| Item | Default | What it does |
|---|---|---|
| Radius | 190 pt | Radius of the branch circles |
| Spacing | 330 | Distance between the centers of the two branch circles. 0 gives a round wreath |
| Start angle / End angle | 14° / 141° | Where the branch starts and ends. The bottom is 0° and the top is 180° |
| Stem width | 3 | 0 draws no stem |
| Pairs | 13 | Number of leaf pairs on each branch (one outer and one inner leaf per pair) |
| Length / Width | 46.5 / 18 | Size of the leaves |
| Outer angle / Inner angle | 41° / 49° | How far the leaves turn away from the branch |
| Add a leaf at the tip | – | Adds one leaf at the end of each branch |

### Notes

- The wreath is drawn at the center of the selected objects, or of the active artboard when nothing is selected
- It is drawn on the active layer, which must not be locked or hidden
- End angle must be larger than Start angle

### Update History

- v1.0.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.3 (2026-12-09): The stepper buttons are no longer redrawn before the dialog box appears, which could slow down opening it (shared part updated)
- v1.0.2 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.1 (2026-11-22): Moved the version from the title bar to the bottom left, next to the script name (click for About This Script)
- v1.0.0 (2026-11-03): Initial version
