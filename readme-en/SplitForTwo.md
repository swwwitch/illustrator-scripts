# Replace an object with a two-color split background

[![Direct](https://img.shields.io/badge/Direct%20Link-SplitForTwo.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/SplitForTwo.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SplitForTwo.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Select a single object (text, a path, a group and so on) and run the script to split its bounding box left/right or top/bottom and replace the object with a two-color background (the original object is deleted).
- The split starts as top/bottom for a tall object and left/right otherwise.
- Set the split position, fills, strokes and corners in the dialog, adjust them while watching the preview, and click OK to commit.

### Main Features

- Split position: Balance sets the width and share (%) of each half with fields and a slider. Turn on Square to split where that side becomes a square.
- Fills: choose whether each half is filled and pick its color. Clicking a swatch opens Illustrator's standard color picker. By default the left (top) half is light gray (RGB 220) and the right (bottom) half dark gray (RGB 128).
- Strokes: add an outer frame around the whole shape and a divider along the split, with their weight and color.
- Corners: round each of the four corners on its own, or turn on Pill shape to make both ends semicircles. With Link (the link icon) on, the top-left setting applies to all four corners.
- Accurate measuring: text is measured from an outlined duplicate, so side bearings do not shift the background (the duplicate is deleted right away). Clip groups are measured by their mask.
- Placement: the result goes on the layer that held the original object. Fills go to the back of the layer and the frame and divider to the front; with Group items on they are grouped together, and the group sits at the front of the layer.

### Usage

1. Select one object
2. Run the script
3. Adjust the values while watching the preview, then click OK

### Options

- Split Direction: Left/Right or Top/Bottom. Press H for left/right and V for top/bottom
- Balance: the width (ruler units) and share (%) of the left (top) and right (bottom) halves. Changing any of them updates the rest. The slider sets the same value; hold Option while dragging to snap to whole units, and Shift+Up/Down moves it by 10% of its range
- Square: splits where that side becomes a square
- Fill: turns Left and Right (Top and Bottom for a top/bottom split) on or off and sets their colors
- Stroke: Outer frame and Divider (also toggled with the F and D keys), Stroke width (in the preference's stroke unit) and Color. Stroke width and Color are dimmed when neither the frame nor the divider is in use
- Corner radius: Pill shape, TL / BL / TR / BR with their radius (ruler units), and Link (the link icon between the two columns)
- Group items: groups the resulting objects together (on by default)
- In the number fields, the stepper buttons on the left or Up/Down step to the next whole number (1.5 → 2), with Shift to the next multiple of 10, and with Option by ±0.1

### Notes

- Clicking OK deletes the original object. Cancel leaves it as it was and restores the selection.
- While the dialog is open, the original object is hidden and the preview is drawn on a dedicated layer (`__SplitForTwo__PreviewLayer__`) that is removed when the dialog closes.
- Clicking OK with an invalid stroke width while the frame or divider is on returns to the stroke width field.
- Pill shape applies a live pathfinder (Add) to the fills and the frame.
- Fill, stroke and corner settings and the dialog position are kept until Illustrator quits. The split direction and Balance are set afresh for each object, and Group items always starts on.

### Article

- [DTP Transit 別館 (Japanese)](https://note.com/dtp_tranist/n/n1b7b8759e53b)

### Update History

- v2.10.19 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v2.9.2 (20260314): Updated the version string and the update date.
- v2.9.4 (20260922): Fixed tooltips that showed internal names such as "tipColorType". Fixed Cancel still moving the original object to the front and dropping the selection. Fixed the object's layer being switched to Print. Fixed preview layers piling up and staying behind for objects on sublayers; the group is now created on the original object's layer. Fixed the default stroke becoming 0 with inch or cm stroke units, which kept the preview from appearing. Fixed the preview disappearing when the stroke width was blank even though neither the frame nor the divider was in use; OK with an invalid stroke width while the frame or divider is on now returns to that field. Fixed the Balance width and percent fields not accepting a decimal point, and Shift+Up/Down not moving the slider left (up) of center. Fixed values typed into the color picker fields not being applied. Fixed an error on whitespace-only text, and misbehavior when run with one character selected while editing text. Fixed the last values getting mixed with SplitBackgroundForTwo, which used the same #targetengine. Fixed "Bottom:" being cut off in English after switching to a top/bottom split, and field labels now end with a colon. Clip groups are now measured by their mask. Rounding now follows the unit size (1 decimal for pt, 2 for mm, 3 for in, cm and larger units), and the last values are kept in pt so they survive a unit change. The color picker position is now kept until Illustrator quits. The object is measured once when the dialog opens, which speeds up the preview. Internal cleanup
- v2.10.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v2.10.1 (20260928): Replaced the Link checkbox with a link icon. The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v2.10.2 (20260928): The button row is now built with the shared part. Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held). Clip groups nested in a group are now measured by their mask too
- v2.10.3 (20260929): The swatches now open Illustrator's standard color picker instead of the script's own dialog
- v2.10.4 (20260929): Dialog opacity changed to 98%
- v2.10.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v2.10.6 (20260930): Button rows with only right-side buttons are now centered
- v2.10.7 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v2.10.8 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v2.10.9 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v2.10.10 (2026-10-03): Units are now shown inside the number fields; removed the unit from the Corner radius panel title and the unit labels to the right of the fields
- v2.10.11 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v2.10.12 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v2.10.13 (2026-10-29): Fixed values being rounded to 2 decimals instead of 3 with in, cm, pica and other units of 10 pt or more. Unit conversion now uses the shared helpers
- v2.10.14 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v2.10.15 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v2.10.16 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v2.10.17 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v2.10.18 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)

