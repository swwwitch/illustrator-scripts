# Place page numbers across artboards

[![Direct](https://img.shields.io/badge/Direct%20Link-AddPageNumberFromTextSelection.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/AddPageNumberFromTextSelection.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddPageNumberFromTextSelection.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that duplicates and places page-number text on every artboard, using the selected point text as a template.
- Start number, prefix, suffix, zero padding, and total page display are configurable, and every change is reflected in the live preview immediately.
- The text is placed on the `_pagenumber` layer, which is created automatically when it does not exist.

<img alt="" src="https://www.dtp-transit.jp/images/ss-672-346-72-20250713-081024.png" width="50%" />

### Main Features

- Generates page numbers that inherit the styling of the selected point text
- Start number, prefix, and suffix
- Zero padding, matched to the digit count of the total (`1` → `01`)
- Total page display (`3/12` format)
- Artboards to leave unnumbered (`1, 3-5` format)
- Justification (align left, center, or right)
- Fit all artboards in the window (on or off; the setting is kept for the next run)
- Live preview, with restoration on Cancel
- Auto-create, temporary unlock, and state restoration for the `_pagenumber` layer
- Tooltips on every control
- Japanese and English UI support

### Process Flow

1. Select a single point text object to use as the page-number template (any layer will do)
2. Configure the start number, prefix, suffix, and other options in the dialog
3. Check the preview
4. Click OK to place page numbers on all artboards (Cancel discards the preview)

### Dialog

| Item | Description |
| --- | --- |
| Prefix | Text placed before the number (e.g. `P.`) |
| Start number | Number assigned to the first artboard that gets a page number |
| Zero padding | Pads with `0` to match the digit count of the total (e.g. `1` → `01`) |
| Suffix | Text placed after the number (e.g. `page`) |
| Show total pages | Shows the number as "current/total" (e.g. `3/12`) |
| Skip artboards | Artboards that get no page number, by their number in the Artboards panel (e.g. `1, 3-5`). Skipped artboards are not counted; the next artboard continues the sequence |
| Justification | Choose align left, center, or right. The template text keeps its visual position, so the numbers grow from the right edge when right-aligned and from the center when centered. The template's own justification is selected at first (none is selected, and nothing changes, when it is justified or similar) |
| Fit All in Window | When on, fits all artboards in the window. When off, returns to the view before the script ran. The setting is kept for the next run (on the first time) |

### Keyboard Shortcuts

| Key | Action |
| --- | --- |
| Up / Down | Steps the start number to the next whole number (the stepper buttons left of the field do the same) |
| Shift + Up / Down | Steps the start number to the next multiple of 10 (also Shift-click on the stepper) |
| Z | Toggles zero padding |
| A | Toggles the total page display |

Z and A do not toggle while the prefix or suffix field has focus — typing takes precedence there (they still work in the start number field).

### Notes

- Select exactly one point text object. The script does not run with area type, type on a path, or multiple objects selected.
- The top-left corner of the template text must be on an artboard.
- Font, size and other styling stay as in the template. Only Justification can be changed.
- Edits to the prefix, suffix, start number, and skipped artboards reach the preview once the field is committed, by pressing Tab or moving focus to another control.
- During preview and on commit, existing text on the `_pagenumber` layer is replaced by copies of the template.
- If the `_pagenumber` layer did not exist beforehand, it is removed on Cancel. On OK it is kept.

### Article

- [DTP Transit 別館 (Japanese)](https://note.com/dtp_tranist/n/ndc3d96ffc335)

### Update History

- v2.4.4 (2027-01-02) Fixed cases where the template text could be lost when rolling back the preview or pasting failed. OK now reports a non-numeric start number, or every artboard being skipped, without closing the dialog. Skip ranges accept the minus sign (`3−5`). The script now checks up front that the template is a single point text object on an artboard. Negative start numbers become 0
- v2.4.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v2.4.2 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)
- v2.4.1 (2026-12-13) Fitting the window can now be turned on and off with the Fit All in Window checkbox (off returns to the view before the run; the setting is kept for the next run). The controls are now grouped into two panels, Page Number and Options
- v2.4.0 (2026-12-13) Added Justification: align left, center, or right, keeping the template text's visual position
- v2.3.1 (2026-12-13) All artboards are now fitted in the window when the script runs, so every previewed number is visible
- v2.3.0 (2026-12-13) Added Skip artboards: the listed artboards get no page number and are not counted, so numbering continues on the next artboard
- v2.2.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v2.2.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v2.2.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v2.2.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v2.2.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v2.2.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v2.2.8 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v2.2.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v2.2.6 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v2.2.5 (2026-09-30): Dropped the script's own rightward shift of the dialog on first open. Button rows with only right-side buttons are now centered
- v2.2.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v2.2.3 (2026-09-29): Dialog opacity changed to 98%
- v2.2.2 (2026-09-28): The button row is now built with the shared part. Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v2.2.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v2.2.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v2.1.0 (2026-07-27): Unified UI wording around "page number". Added tooltips. Checkbox toggles and committed field edits now refresh the preview. Fixed detection of a nested `_pagenumber` layer, excluded off-artboard text from numbering, and made a failed cut abort instead of deleting the existing text. Consolidated internal routines.
- v2.0.1 (2026-05-16): Internal cleanup. Improved template detection on commit, preview undo tracking, and `_pagenumber` restoration.
- v2.0 (2026-01-08): Added rollback-based preview management.
- v1.9 (2025-08-10): Added auto-create, temporary unlock, and restoration for the `_pagenumber` layer.
- v1.8 (2025-06-25): Added live preview and all-artboards duplication.
- v1.0 (2025-06-25): Initial release
