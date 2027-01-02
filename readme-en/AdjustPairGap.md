# Set the gap and position from a side you fix

[![Direct](https://img.shields.io/badge/Direct%20Link-AdjustPairGap.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/AdjustPairGap.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AdjustPairGap.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Sets the gap and the position of the selected objects to a value you specify. The side marked as fixed stays put and only the rest move. The preview on the artboard updates as you change values and options, and OK keeps exactly what you see.

### Main Features

- Three modes: even spacing inside a group, nearest-neighbour pairs, and margins from an artboard edge
- Key Object is picked from the top/left/right/bottom cells of the anchor grid. Left or right adjusts horizontally, top or bottom vertically
- The gap accepts negative values, so objects can overlap
- A single Position panel that switches between horizontal and vertical with the Key Object side, relabelling its radios left/right or top/bottom
- Alignment perpendicular to the gap (none / left (top) / center / right (bottom)), plus an extra offset from there
- Text alignment (auto / left / center / right / justify) as icon buttons
- Preview Bounds switches between visible bounds (stroke and effects included) and geometric bounds
- The stepper buttons and arrow keys step the numeric fields to the next whole number (1.5 → 2; Shift to the next multiple of 10, Option by 0.1)
- Keyboard shortcuts for alignment (L / C / R for the horizontal direction, T / M / B for the vertical one)
- Values follow the current ruler unit
- Remembers the dialog state and restores it next time
- Japanese and English UI

### Usage

1. Select two or more objects.
2. Run the script.
3. Choose the mode, the key object and the gap, check the preview, and click OK.

### Modes

| Mode | What it does |
| --- | --- |
| Group | Lays out the contents of each selected group so every adjacent gap is equal (3+ objects supported) |
| Auto Pair Detection | Pairs the selected objects by nearest neighbour and sets the gap of each pair |
| Artboard | Sets the distance from the artboard edge chosen in Key Object (top/left/right/bottom) to each selected object to the Artboard value |

Group is preselected when every selected object is a group, otherwise Auto Pair Detection (a remembered setting wins over both).

### Options

**Key Object**

A 3×3 anchor grid; click the top, left, right, or bottom cell (the center and corners cannot be chosen). The object on the chosen side stays put and the rest move relative to it.

| Chosen side | Gap direction | Position panel |
| --- | --- | --- |
| Left / Right | Horizontally | Vertical |
| Top / Bottom | Vertically | Horizontal |

**Offset**

The number field shows the current ruler unit, e.g. `10 mm`. The Position panel does the same.

| Item | What it does |
| --- | --- |
| Gap | The gap between objects (Group, Auto Pair Detection); a negative value overlaps them. Starts at the selection's current average gap |
| Preview Bounds | On: measure by visible bounds (incl. stroke/effects). Off: geometric bounds |

**Artboard**

Active only in Artboard mode. The number field shows the current ruler unit.

| Item | What it does |
| --- | --- |
| Distance | Distance from the artboard edge chosen in Key Object. Starts at the selection's current average distance |

**Position**

There is one panel, and it switches to whichever direction is perpendicular to the Key Object side. Which orientation is live shows in the radio labels — left/right for horizontal, top/bottom for vertical. Its number field shows the current ruler unit. The horizontal and vertical settings are remembered separately, so switching the key side away and back brings your values back.

| Item | What it does |
| --- | --- |
| Align | Aligns the moving side to the key object's left (top) / center / right (bottom). "None" leaves it alone |
| Position | Nudges the moving side further after alignment (positive = right for horizontal, down for vertical). Held at 0 while Center is selected |

**Text alignment**

Five icon buttons; the active one is drawn inverted.

| Button | What it does |
| --- | --- |
| A (Auto) | Area text is justified. Point text follows the Position panel's alignment when stacked vertically, or the Key Object side (left/right) when laid out horizontally |
| Left / Center / Right / Justify | Applies the same justification to every selected text (Justify aligns the last line left) |

### Notes

- At least two objects must be selected.
- Group mode skips objects that are not groups, and groups with fewer than two children.
- In Auto Pair Detection mode, an odd selection leaves one object without a partner, and it is skipped.
- Pairing always uses the centers of the geometric bounds. Preview Bounds only changes how the gap is measured, never which objects are paired.
- Clip groups are measured against their clipping path, so artwork hidden by the mask is not counted.
- Changing the justification keeps the text's visual position (the frame is moved back so point text does not shift around its anchor).
- The live preview is the result. Cancel reverts both the positions and the text justification.
- The alignment shortcuts (L / C / R, T / M / B) do nothing while a modifier key is held, so Cmd+C and friends keep working.
- All settings are remembered for the Illustrator session. Mode and gap depend on the selection, so they are re-derived from it after an Illustrator restart.

### note

https://note.com/dtp_tranist/n/nc8fab19d8164

### Update History

- v1.4.18 (2027-01-02): Fixed the script name and version at the bottom left of the window, and "DTP Transit" at the bottom right, not being shown
- v1.4.17 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20260608): Initial release (auto pair detection, preview bounds, arrow-key stepping)
- v1.1.0 (20260609): Added group mode
- v1.2.1 (20260610): Added the vertical axis and the alignment (moved side) panel
- v1.2.2 (20260611): Added settings persistence and clip-group bounds handling
- v1.3.0 (20260628): Added artboard mode, text alignment, position offsets and alignment shortcuts
- v1.3.1 (20260629): Reorganized the dialog naming and panels
- v1.3.2 (20260906): Merged the Horizontal/Vertical panels into a single Position panel, renamed the old Position panel to Offset and moved the unit into its title, turned text alignment into icon buttons, and fixed modified keystrokes being swallowed and text shifting on justification changes
- v1.4.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.4.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.2 (20260928): The button row is now built with the shared part. Settings are now saved through the shared part (stored in Folder.userData/illustrator-scripts/AdjustPairGap.json; mode and gap in $.global). Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held). Clip groups are measured by their masks, including text masks and clip groups nested inside groups
- v1.4.3 (20260929): Dialog opacity changed to 98%
- v1.4.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.4.5 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.4.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.4.7 (2026-10-03): Key Object is now a 3×3 anchor grid instead of radios arranged as a cross. Fixed the preview not updating when the gap or position was changed with the arrow keys. Mode and Offset, and Key Object and Artboard, now sit side by side in two columns. The distance from the artboard edge is now set in its own Artboard panel instead of sharing the Offset gap
- v1.4.8 (2026-10-03): Number fields now show their unit inside the field; removed the units from the panel titles
- v1.4.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.4.11 (2026-10-29) Rewrote a nested ternary as if/else so text justification follows the fixed side for side-by-side pairs
- v1.4.12 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.4.13 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.14 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.15 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.4.16 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)

