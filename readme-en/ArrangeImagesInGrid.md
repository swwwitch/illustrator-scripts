# Arrange the selected placed images in a grid

[![Direct](https://img.shields.io/badge/Direct%20Link-ArrangeImagesInGrid.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/ArrangeImagesInGrid.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArrangeImagesInGrid.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Rearranges the selected placed images in a grid with the number of columns and spacing you set. You can also choose the order and the image size while watching a live preview.

### Main Features

- Set Columns, and the number of rows follows from the number of images
- Set the horizontal and vertical spacing (the link icon keeps them equal)
- Order by Position (from top left), Stacking order (front first) or File name. Numbers in file names compare by value
- Size can be Keep, Match widths, Match heights or Fit in box. Proportions are kept
- Choose one of nine points to place images smaller than their cell
- Same size for all cells matches every cell to the largest image

### How to Use

1. Select the placed images to arrange
2. Run the script and set the columns, spacing, order and so on
3. Check the preview and click OK. Cancel restores the original layout

### Notes

- Targets are linked images, embedded images and groups containing images. Other objects do not move
- Clip groups are measured by their mask
- The top left of the whole selection is used as the origin
- Strokes and effects scale together with the images when they are resized
- Settings are kept until you quit Illustrator, except for the columns, width and height

### Update History

- v1.0.2 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.1 (2026-12-09): The stepper buttons are no longer redrawn before the dialog box appears, which could slow down opening it (shared part updated)
- v1.0.0 (2026-11-21): Initial version
