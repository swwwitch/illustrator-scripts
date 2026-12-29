# Build leader lines at a given angle from the bounds

[![Direct](https://img.shields.io/badge/Direct%20Link-LeaderLineBuilder.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/LeaderLineBuilder.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LeaderLineBuilder.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Builds leader lines at a specified angle from the bounding box of the selected paths or groups.
- Each leader line is a three-point shape: a diagonal segment plus a horizontal segment.
- Angle, direction, line style, tip marker and edge are adjusted with a live preview in the dialog.
- The selected object is replaced by the leader line (the shape acts as a construction guide).

### How to use

1. Select a path (2 or more points) or a group to use as the reference.
2. Run the script and adjust the settings in the dialog.
3. Click OK. The selected object is replaced by the leader line.

Selecting a text frame together with the object switches to text alignment mode. The direction is detected from the relative position of the object and the text, the horizontal end is aligned to the matching edge of the text, and the bend point is offset from the text by the given distance.

### Dialog settings

| Item | Description |
| --- | --- |
| Apply Scope | "Update all" applies every setting. "Keep each direction" keeps the direction stored in each selected leader line |
| Angle | Angle of the diagonal segment (greater than 0, less than 90). Presets: 30° / 45° / 60° |
| Diagonal Direction | Where the leader line runs (upper left, lower left, upper right, lower right) |
| Line Style | Line color (black / white / custom), stroke width, line end shape (none / round) |
| Tip Marker | A circle or an arrow at the tip. Filled or outlined, with a size |
| Group items | Groups the line, tip marker and edge together |
| Edge | Places a thicker copy of the line and tip marker behind them. The color can be chosen |
| Text | Distance to the text (pt). Available only when a text frame is also selected |
| Zoom | Changes the view zoom while the dialog is open. "Defer redraw" skips redrawing while dragging |

Stroke width and tip marker size follow the stroke unit in your preferences. The distance to text is always in points.

In numeric fields the stepper buttons and the arrow keys step the value: the angle to the next whole number (1.5 → 2), the widths, size and distance by 0.1. Shift snaps to the next multiple of 10, Option (Alt) steps by 0.1.

### Re-applying

Leader lines created with "Group items" store the bounding box and direction of the original object as tags. Selecting such a leader line and running the script again rebuilds it at the same position from the stored information.

When several leader lines are selected at once, "Keep each direction" is preselected so that everything except the direction (color, stroke width, tip marker and so on) can be updated in one pass.

### Process flow

1. Verify that a document is open and objects are selected
2. Collect the targets (paths, groups) and text frames from the selection
3. Measure the bounding box and stroke attributes of each target
4. Compute the three points from the dialog settings and draw the edge, line and tip marker (preview)
5. On OK, remove the original object and replace it with the leader line

### Notes

- The original object is deleted. Duplicate it first if you need to keep it.
- The angle must be greater than 0 and less than 90; other values cannot be confirmed.
- With "Group items" off, no tags are written, so the result cannot be re-applied later.
- An arrow tip marker is always filled; the outlined option is not available for it.
- Colors are created to match the document color space (CMYK or RGB).

### Changelog

- v1.6.13 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.6.12 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.6.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.6.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.6.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.6.8 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.6.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.6.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.6.5 (2026-10-01) The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.6.4 (2026-09-30) : Fixed an error when running with characters selected by the Type tool
- v1.6.3 (2026-09-29) : Dialog opacity changed to 98%
- v1.6.2 (2026-09-28) : Clip groups are now measured by their mask
- v1.6.2 (2026-09-28) : The button row is now built with the shared part
- v1.6.1 (2026-09-28) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.6.0 (2026-09-27) : Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.5.2 (2026-08-12) : Fixed the tip marker being placed on the wrong end in text alignment mode, fixed "Group items" being unavailable when the edge is on without a tip marker, reorganized the internal structure

### Script info

- Version: v1.6.8
- First release: 2026-03-06
- Last updated: 2026-10-04
- Article: https://note.com/dtp_tranist/n/n506df641d5c5
