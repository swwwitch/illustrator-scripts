# Trim an image with break lines

[![Direct](https://img.shields.io/badge/Direct%20Link-TrimWithBreakLine.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/mask/TrimWithBreakLine.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TrimWithBreakLine.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Select an object (image, group, path, …) and a path drawn over it: the script builds the two parts without the covered area and closes them up to a set gap.
- A path spanning the artwork horizontally splits it top and bottom, one spanning it vertically splits it left and right (decided from how much of the artwork it spans).
- When the path reaches an edge of the artwork (its top edge, say), the script keeps that side only and trims the rest away, leaving a single part.
- Handy for shortening long screenshots or menus while keeping both ends visible.
- The cut edge can be bent with a Flag, Rise or Straight warp or made jagged with a zig zag, and break lines can be drawn along it.

<img alt="The Trim with Break Lines dialog" src="../png/ss-840-862-144-20260927-052248.png" width="50%" />

### Features

- Trims the artwork to the width of the mask path (its height when cutting left and right), which can be scaled in percent
- Picks the cut direction automatically (top/bottom or left/right)
- Cut-edge shape from Flag, Rise, Straight or Jagged, with the bend set in percent and the jagged edge set by size and ridges
- Both cut edges share the same shape, so the gap stays even after closing up
- Keeps one side only, with a single break line, when the path covers an edge of the artwork
- Gap between the parts, entered in the ruler unit
- Break lines along the cut edge (solid or dashed, segment count, cap)
- Groups each break line with the part it belongs to
- Live preview from the moment the dialog opens
- Restores the settings used last time (`~/Library/Application Support/illustrator-scripts/TrimWithBreakLine.json`)
- Distances use the ruler unit, the stroke weight uses the Stroke unit (Preferences › Units)

### How to use

1. Draw a rectangle (or any path) over the area to drop, then select it together with the artwork (image, group, path, …). To keep one side only, draw it over the area to keep, reaching past that edge of the artwork.
2. Run the script.
3. Set the cut-edge shape, the gap and the break lines in the dialog while watching the preview.
4. Click OK. The original artwork and the mask path are removed, and the new parts are selected.

The path acts as the mask shape, and its size across the cut sets the finished size (when the artwork is a path too, the one in front is the mask). The cut direction follows how much of the artwork's width and height the path spans.

Drawn inside the two edges along the cut (the top and bottom edges when cutting top and bottom), it leaves two parts with that area dropped. Drawn over one of those edges, it leaves the covered side only as a single part, and the Gap field goes unused. Covering both edges leaves nothing to keep, so the script stops.

### Dialog

| Item | Description |
| --- | --- |
| Width / Height (along the cut edge) | Size the artwork is trimmed to (%). 100% matches the mask shape. Width when cutting top and bottom, height when cutting left and right |
| Height / Width (cut direction) | Size of the area to remove (%). 100% matches the mask shape. Height when cutting top and bottom, width when cutting left and right |
| Offset | Position of the mask shape (ruler unit). Positive moves it down or right, negative up or left |
| Flag / Rise / Straight / Jagged | Shape of the cut edge: Flag waves, Rise curves up toward one side, Straight slants in a straight line, Jagged zigzags |
| Bend | How much the cut edge bends (-100 to 100%); for Straight, how much it slants. 0 cuts straight across; negative values reverse the direction |
| Size | Height of the Jagged ridges (ruler unit). 0 cuts straight across |
| Ridges | Number of Jagged ridges across the cut edge (0 to 100). 0 cuts straight across |
| Gap | Distance between the two parts after closing up (ruler unit). Unused when only one side is kept |
| Add break lines | Draws a break line along each cut edge |
| Weight | Stroke weight of the break lines (Stroke unit) |
| Cap | Butt or Round. Round rounds the line ends (each dash when dashed) |
| Line style | Solid or dashed |
| Segments | Number of dashes. Dash and gap are equal, and both ends finish with a dash |
| Group with parts | Groups each break line with the part it was cut from |

### Keyboard

The up/down buttons to the left of each number field work the same way as the arrow keys.

| Key | Action |
| --- | --- |
| Up / Down (click) | Step to the next whole number (1.5 → 2, 2 → 3) |
| Shift + Up / Down (Shift-click) | Snap to the next multiple of ten (232 → 240) |
| Option + Up / Down (Option-click) | Change by 0.1 (by 1 for Ridges and Segments) |

### Notes

- Select exactly two objects: the artwork and one path.
- The mask path must leave at least one of the two edges along the cut direction clear.
- The tone of the lines is set by `RULE_STROKE_GRAY` at the top of the script.
- Clicking OK stores the settings and the next run starts from them.
- The preview is built from duplicates; Cancel removes them and restores the original selection.

### Article

- [DTP Transit (Japanese)](https://note.com/dtp_tranist/n/n2483bd96e284)

### Update history

- v1.3.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.1 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.3.0 (2026-10-11) Added a Reset button on the left of the button row to restore every setting to its default
- v1.2.8 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.2.7 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.2.6 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.2.5 (20260930) : Button rows with only right-side buttons are now centered
- v1.2.4 (20260930) : Fixed an error when running with characters selected by the Type tool
- v1.2.3 (20260929) : Dialog opacity changed to 98%
- v1.2.2 (20260928) : The button row is now built with the shared part. Settings are now saved through the shared part (stored in `~/Library/Application Support/illustrator-scripts/TrimWithBreakLine.json`; the old `TrimWithBreakLine/settings.txt` is carried over once). When the artwork is a clip group, the cut direction and position are now based on the mask
- v1.2.1 (20260928) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.0 (20260927) : Added stepper buttons to the left of the number fields. The arrow keys now share the steppers' logic, Up / Down moves to the next whole number (1.5 → 2) and Shift + Up / Down to the next multiple of ten
- v1.1.0 (20260927) : The cut-edge shape radio buttons are now icon buttons that show each shape
- v1.0.8 (20260925) : Added Jagged (the Zig Zag effect) to the cut-edge shapes, with its size and ridges. The cut-edge shape radio buttons are now laid out in two rows of two
- v1.0.7 (20260923) : Added the size along the cut edge (width when cutting top and bottom, height when cutting left and right) to the Mask shape panel. Renamed the Rise (straight) style to Straight, dropped the Warp style label and put Flag, Rise and Straight in one row. Reviewed the UI wording: the title is now Trim with Break Lines, the Trim panel is now Cut edge and the cap option None is now Butt; tooltips were rewritten to match the actual behavior and added to the panels, the styles and the row labels
- v1.0.6 (20260921) : When cutting left and right, the left part now stays in place and the right part closes up to it
- v1.0.5 (20260921) : Bend now accepts negative values (-100 to 100%) to bend the cut edge the other way
- v1.0.4 (20260921) : A path covering an edge of the artwork now keeps that side only. Added the Rise (straight) cut-edge style. Stacked the radio buttons (style, line style, cap) and shortened the number fields by one character
- v1.0.3 (20260921) : The cut direction is now decided from how much of the artwork the path spans. Unified the wording around "break lines" and matched the tooltips for weight, gap and offset to the actual unit and direction
- v1.0.2 (20260921) : Left/right cutting with automatic direction detection; any object can be the artwork; settings are restored. Added the Mask shape panel (height and offset) and the stroke weight of the break lines; distances use the ruler unit and the weight uses the Stroke unit
- v1.0.1 (20260921) : Initial release
- v1.2.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
