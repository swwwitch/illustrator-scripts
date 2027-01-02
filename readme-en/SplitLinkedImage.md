# Split linked images into a grid

[![Direct](https://img.shields.io/badge/Direct%20Link-SplitLinkedImage.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/SplitLinkedImage.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SplitLinkedImage.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Cuts the selected linked images into a grid with the number of columns and rows you set. Each piece becomes its own clip group.

### Main Features

- Splits several linked images at once
- Overlaps neighboring pieces slightly to hide the seams
- Adds rules along the cuts or rounded corners
- Puts the pieces into a single group

### How to Use

1. Select linked images
2. Run the script and set Columns and Rows under Split Count
3. Set the Options if needed and click OK

### Options

The dialog box has the following items.

| Item | Default | What it does |
|---|---|---|
| Columns / Rows | 2 / 1 | How many pieces to cut across and down |
| Overlap | 0 | How far neighboring pieces overlap |
| Create Group | – | Puts the pieces into a single group |
| Add Stroke | – | Draws a rule along each cut |
| Apply Round Corners | Radius 3 | Rounds the corners of each piece. The radius is in the ruler unit |

### Notes

- The image itself is not cropped; copies of it are masked. The original image is removed
- Anything other than linked images, such as embedded images, is skipped and counted at the end
- Either Columns or Rows must be 2 or more

### Update History

- v1.1.14 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.13 (2026-12-09): The stepper buttons are no longer redrawn before the dialog box appears, which could slow down opening it (shared part updated)
- v1.1.12 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.11 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (shared part updated)
- v1.1.10 (2026-11-05): Moved the version from the title bar to the bottom left of the dialog box, small and dimmed (shared part added)
- v1.1.9 (2026-10-29): With the ruler unit set to Ha (H), the fields now show "H" instead of "Q"
- v1.1.8 (2026-10-16): Right-only button rows are now centered when the dialog box's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.7 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-09-19): Initial version
