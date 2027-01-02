# Reduce anchor points by replacing curves with arcs

[![Direct](https://img.shields.io/badge/Direct%20Link-SimplifyArcPoints.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/path/SimplifyArcPoints.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SimplifyArcPoints.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Replaces curves that have too many anchor points with circular arcs, reducing the points while keeping nearly the same shape. Use it to tidy circles and rounded corners in traced or converted artwork.

### Main Features

- Keeps straight parts and replaces only the curved parts with arcs
- Turns closed paths without straight parts into circles with four anchor points
- Shows the number of anchor points before and after
- Lets you check the shape in a preview
- Handles paths inside groups and compound paths

### How to Use

1. Select the paths
2. Run the script and check the preview and the number of anchor points
3. Click OK

### Notes

- Each continuous curve is treated as a single arc, so curves that are not circular, such as ellipses and freeform curves, change shape
- Adjust how lines and curves are told apart with `LINE_LENGTH_RATIO` and `SHORT_LINE_RATIO` at the top of the script

### Update History

- v1.0.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.3 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.2 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (shared part updated)
- v1.0.1 (2026-11-05): Moved the version from the title bar to the bottom left of the dialog box, small and dimmed (shared part added)
- v1.0.0 (2026-10-17): Initial version
