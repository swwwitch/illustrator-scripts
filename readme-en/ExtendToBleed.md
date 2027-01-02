# Extend objects at the artboard edge to the bleed

[![Direct](https://img.shields.io/badge/Direct%20Link-ExtendToBleed.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/ExtendToBleed.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ExtendToBleed.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Extends the sides of objects that lie within a given distance of the artboard edge out to the bleed (3 mm by default). Sides away from the edge stay where they are.

### Main Features

- Checks each artboard edge separately and extends only the sides near it (two sides for an object in a corner)
- Also extends sides that are already past the edge but fall short of the bleed
- Handles paths inside groups, compound paths and the masks of clip groups
- Targets the selected objects, the current artboard or all artboards
- Shows how many objects will be extended before you run it

### How to Use

1. Select the objects to extend, if needed
2. Run the script and set the target, From the edge and Bleed
3. Check the count and click OK

### Notes

- The script does not scale objects; it moves the anchor points near the edge outward. Curved shapes such as circles change shape on the extended side
- Images, symbols and similar objects cannot be extended. Those that fall short of the bleed are counted under Not supported (images etc.); adjust them by hand
- Text, guides, and locked or hidden objects and layers are skipped
- Sides are not extended toward a neighboring artboard that is closer than the bleed
- Stroke width is ignored; the position of the path is used

### Update History

- v1.0.0 (2027-01-02): Initial version
