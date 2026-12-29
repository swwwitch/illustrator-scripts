# Draw a curly bracket against a live preview

[![Direct](https://img.shields.io/badge/Direct%20Link-AiCurlyBracketMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/path/AiCurlyBracketMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiCurlyBracketMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Creates a curly bracket path. The on-artboard preview updates as the two radii, the center shift, the length and the stroke settings change, and Create commits exactly what is shown. Running it with a selection seeds the size and direction from that selection and hugs its edge.

<img alt="The Create Curly Bracket dialog" src="../png/ss-640-1096-144-20260905-113846.png" width="50%" />

### Features

- Four directions — up, down, left and right. Choosing where the middle point faces rotates the whole geometry
- Separate radii for the middle and the ends; Link (the link icon to the right of the radii) makes the end radius follow the center one and dims its field
- Length is the overall length of the bracket: changing a radius keeps it, and resizes the straight sections instead
- Center Shift slides the middle point along the length while the overall length holds
- Chamfer replaces the arcs with straight runs, by applying a Zig Zag effect
- Extension that runs outward from both ends
- Stroke width, cap (none / round) and corner shape (miter / round join); switching the cap switches the corner to match
- A dropdown applies any brush held in the bundled `brushlibrary.ai` ("None" leaves a plain stroke)
- Automatic placement against the selection, with an adjustable offset
- Brackets are marked, so selecting one and running again redraws it in place, facing the same way
- The stepper buttons (∧∨) and arrow keys step the numeric fields (to the next whole number, e.g. 1.5 → 2; Shift to the next multiple of 10; Option by 0.1), noted in every field's tooltip
- Dialog state is remembered for the rest of the Illustrator session and restored on the next run
- Japanese / English UI

### Usage

1. Select the object to work from (running with nothing selected is fine).
2. Run the script.
3. Adjust the values, check the preview on the artboard, and click Create.

After Create, only the new bracket is left selected, so running the script again redraws it in place.

### Selection and placement

What the selection is decides how it is treated.

| Selection | Treated as |
| --- | --- |
| A bracket this script made | A redraw. Rebuilt on the same center and facing the same way; the original is removed on Create (Offset is dimmed) |
| A single open path | A size reference. Hidden as the dialog opens, and removed on Create |
| Several objects, text, or a closed path | Something to bracket. Left untouched |
| Nothing | The bracket is centered on the artboard (Offset is dimmed) |

The initial direction comes from the selection too. Switching the direction in the dialog re-reads the length across it: the height for left/right, the width for up/down.

| Selection | When taller than wide | When wider than tall |
| --- | --- | --- |
| Size reference (a single open path) | Left | Up |
| Something to bracket | Right | Down |

The bracket is placed so that its arm ends touch the edge of the selection. Offset sets the gap from that edge.

### Options

**Shape & Size**

| Item | Description |
| --- | --- |
| Center Radius | Radius of the arcs that form the point in the middle (mm). **0 drops the point and leaves a straight line** |
| End Radius | Radius of the arcs that curl outward at both ends (mm). **0 leaves a right angle** with no arc. While Link is on it follows the center radius and cannot be edited |
| Chamfer | Applies a Zig Zag effect (size 0, ridges 0) so the arcs become straight chamfers |
| Direction | Where the middle point faces (up / down / left / right) |
| Center Shift | Moves the middle point along the length (mm, 0 keeps it centered). Up for a left/right bracket, right for an up/down one; negative reverses. The overall length is unchanged |
| Length | Overall length of the bracket (mm). The straight sections are derived as "length / 2 − end radius − center radius" |
| End Extension | Straight run added at both ends, away from the middle (pt). With a zero end radius it turns at a right angle |
| Offset | Gap between the selection and the bracket (mm) |

**Stroke (Width & Shape)**

| Item | Description |
| --- | --- |
| Stroke Width | Stroke width of the bracket (pt) |
| Cap | Butt Cap / Round Cap |
| Corner Shape | Miter join / Round join |
| Brush | Applies a brush from `brushlibrary.ai` ("None" leaves a plain stroke) |

### Notes

- The initial radius is the overall length divided by 15. Once the dialog is open, the radii and the length are independent.
- When the overall length falls below twice the sum of both radii, the straight sections collapse to zero and the bracket is arcs only.
- Closing the dialog any other way (Cancel, ESC) removes the preview and restores the hidden reference path.
- The dialog state is stored whenever the dialog closes, Cancel included, and is gone once Illustrator quits. Running with a selection re-derives the length, direction and radii from that selection, so the selection wins over the stored state.
- Chamfer is applied as an effect, so the path itself keeps its curves until the appearance is expanded. It is not carried over when a bracket is selected and redrawn (the dialog's stored state restores it within the same session).
- The Brush row appears only when `brushlibrary.ai` sits in the same folder as the script. Without the library the dialog is exactly what it was, stroke settings only.
- Picking a brush brings that brush into the document's Brushes panel, and it stays there even when the dialog is cancelled. "Touch Calligraphic Brush", the default every document already carries, is left out of the list.
- The script does not run when the active layer is locked or hidden.

### Article

https://note.com/dtp_tranist/n/nd6b3e36ff79d

### Update History

- v1.1.15 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20260905) : Initial release
- v1.0.1 (20260906) : The center radius now accepts 0
- v1.0.2 (20260906) : Brushes can be picked from the bundled `brushlibrary.ai`
- v1.1.0 (20260927) : Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.1 (20260928) : Replaced the Link checkbox with a link icon
- v1.1.2 (20260928) : The button row is now built with the shared part
- v1.1.1 (20260928) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.3 (20260929) : Dialog opacity changed to 98%
- v1.1.4 (20260930) : Fixed an error when running with characters selected by the Type tool
- v1.1.5 (20260930) : Button rows with only right-side buttons are now centered
- v1.1.6 (2026-10-01) Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.1.7 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.8 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

