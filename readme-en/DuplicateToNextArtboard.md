# Duplicate or move selected objects to the next artboard

[![Direct](https://img.shields.io/badge/Direct%20Link-DuplicateToNextArtboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/DuplicateToNextArtboard.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/DuplicateToNextArtboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Duplicates or moves the selected objects to the same position on the next artboard.

### Main Features

- Choose Duplicate or Move in the dialog (the last choice is remembered)
- Keeps the distance from the artboard's top-left corner
- When objects on several artboards are selected, each goes to the artboard after its own
- The duplicated or moved objects are selected afterward, so running the script again continues to the following artboard

### How to Use

1. Select the objects
2. Run the script and choose Duplicate or Move
3. Click OK

### Notes

- "Next" follows the order in the Artboards panel
- Objects on the last artboard are left as they are (the script does not wrap around to the first artboard)
- Objects outside every artboard are treated as being on the current artboard
- Each copy goes on the same layer as its original, directly in front of it

### Update History

- v1.0.0 (2027-01-02): Initial version
