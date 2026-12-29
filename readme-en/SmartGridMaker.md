# Generate a border and grid in one pass

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartGridMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/SmartGridMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartGridMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Builds a border and a grid in one pass, based on a selected rectangle or on the artboard.

The outer frame (edge extension, line caps, rounded corners), the title area, the inner-area offsets and column and row divisions, the line types, and a bleed-aware frame are all set in a single dialog with a live preview.

### Main features

- Works from a selected rectangle, or from the artboard when nothing is selected
- Margins (top, bottom, left, right, with link) for artboard-based runs
- Outer frame edge extension, line caps (Butt, Round, Projecting) and rounded corners
- Title area (top, bottom, left or right position, size, fill, divider, divider extension)
- Inner-area offsets (top, bottom, left, right, with link), column and row counts with spacing, cell fills and dividers
- Divider line types (Solid, Dashed, Dotted)
- Bleed-aware frame, 3 mm (artboard-based runs only)
- Zoom and pan plus view commands in the Display tab (Fit Artboard in Window, Actual Size, Fit All in Window)
- The stepper buttons and the Up and Down keys step the numeric fields to the next whole number (1.5 → 2; Shift to the next multiple of 10, Option for ±0.1)
- Tooltips on every option
- Dialog with a live preview
- Values are entered in Illustrator's ruler unit
- Dialog settings are restored on the next run (reset when Illustrator restarts)
- Japanese and English UI

### Usage

1. Select a rectangle to use as the base. To use the artboard instead, run the script with nothing selected.
2. Run `SmartGridMaker.jsx`.
3. Configure the settings in the dialog tabs.
4. Adjust the values while checking the preview.
5. Click OK to generate the result.

### Tabs and settings

| Tab | Settings |
| --- | --- |
| Artboard | Margins (top, bottom, left, right, link), frame (width, bleed, rounded corners) |
| Outer | Keep outer frame, rounded corners, edge extension, line caps, title area |
| Inner Area | Offsets (top, bottom, left, right, link), column and row counts, spacing, fill, dividers, line type |
| Display | Zoom, horizontal and vertical pan, view commands |

The Artboard tab is hidden when the script starts from a selected rectangle; margins and the frame apply to artboard-based runs only.

### Notes

- Rounded corners and the edge extension cannot be combined: turning one on turns the other off.
- Any edge extension other than zero splits the outer frame into four straight lines and removes the original rectangle.
- Line caps are only available while the outer frame is split into four lines (Keep outer frame, with a non-zero edge extension).
- The title area reuses the outer frame's radius on the two corners that match its position, and never rounds the inner area.
- The default title size is one fifth of the height for a top or bottom title, and one fifth of the width for a left or right one.
- A positive divider extension shortens the divider at both ends; a negative one extends it.
- While the inner-area Fill is off, no cell fills are created, so the preview matches the result.
- Columns and rows are capped at 100.
- Bleed applies to the frame only, never to the base rectangle.
- Values follow Illustrator's ruler unit; each default is defined in millimetres and converted to the current unit.
- Cancelling drops the generated items and also restores the selected rectangle's fill and stroke as well as the view.
- On an artboard-based run, a locked or hidden active layer makes the base rectangle impossible to create, so the script reports it and stops.
- The selection is cleared after the run. Internal tags are kept in the Note field only, and the names shown in the Layers panel are cleared.
- Dialog settings persist only while Illustrator is running.

### Article

[Generate a frame and grid with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/n2b01f896c423)

### Changelog

- v1.7.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.13 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.7.12 (2026-12-03) Fixed the script name and version not showing at the bottom left
- v1.7.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.7 (2026-10-03): Number fields now show the unit inside the field; removed the unit from the panel title and beside the fields
- v1.7.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.7.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.7.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.7.3 (2026-09-29): Dialog opacity changed to 98%
- v1.7.2 (2026-09-28): The button row is now built with the shared part. Rectangles inside groups can now be used as base rectangles (clip masks, guides, locked and hidden paths are skipped)
- v1.7.1 (2026-09-28): Replaced the Link checkbox with a link icon
- v1.7.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.6.1 (2026-09-16): Revised the UI wording (tab names, the title area's Divider and Extend divider options, line types as Solid, Dashed and Dotted) and added tooltips to every option. Fixed 15 issues, including the preview not matching the result, short edges turning inside out with the edge extension, and the inner area disappearing for a left or right title. Reorganised the internal naming and structure
- v1.4.1 (2026-02-24): Improved the stability of rounded-corner handling (Error 23)
- v1.4.0 (2026-02-24): Added rounded corners for the title area and a Display panel
- v1.3.0 (2026-02-24): Split margins into four sides with link support and refactored UI construction
- v1.2.0 (2026-02-24): Changed the inner area offset UI to a three-column layout and added rounded corners to the outer area
- v1.1.0 (2026-02-24): Separated preview and generation and added session restore
- v1.0.0 (2026-02-24): Initial version
