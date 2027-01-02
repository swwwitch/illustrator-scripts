# Increase the font size of text by 10, or the stroke weight of other objects by 1

[![Direct](https://img.shields.io/badge/Direct%20Link-AdjustFontSizeOrStroke+10.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AdjustFontSizeOrStroke+10.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AdjustFontSizeOrStroke+10.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Increases the font size of selected text by 10, or the stroke weight of other selected objects by 1, in the units set in Preferences. It is a variant of [AdjustFontSizeOrStroke](AdjustFontSizeOrStroke.md), meant to be assigned to its own keyboard shortcut.

### Main Features

- Text: increases the font size by 10 in the Type unit under Preferences > Units (10 pt for points, 10 Q for Q)
- Characters with different sizes each change from their own size
- With characters selected by the Type tool, only those characters change
- Other objects: increases the stroke weight by 1 in the Stroke unit under Preferences > Units (1 pt for points, 1 mm for millimeters)
- Goes inside groups and compound paths, handling text and paths in the same selection

### How to Use

1. Select text or paths
2. Run the script (no dialog box appears)

### Notes

- The font size stays within 5.5–1296 pt and the stroke weight within 0.1–1000 pt
- Character strokes on text and strokes added in the Appearance panel are not changed
- Locked or hidden objects inside groups are left alone
- With fixed (non-auto) leading, larger text may look cramped
- To change the amount, edit `SW_STEP_SIGN` (direction) and `SW_STEP_MULTIPLIER` (multiplier) at the top of the script

### Update History

- v1.0.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.3 (2026-12-03): Added as a variant of AdjustFontSizeOrStroke
