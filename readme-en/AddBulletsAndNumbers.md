# Add Bullets and Numbers to Line Heads

[![Direct](https://img.shields.io/badge/Direct%20Link-AddBulletsAndNumbers.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/AddBulletsAndNumbers.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AddBulletsAndNumbers.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that adds a bullet symbol or sequential numbers to the head of each line in the selected text frames.
- When the dialog opens, the type, glyph, number style and delimiter are detected from the existing leading markers, so you can carry on from what is already there.
- The marker's font, scale and color, and the paragraph settings (leading, space before/after, justification, indents) are set in the same dialog.
- Every setting is reflected in a live preview, and Cancel restores the original state.
- Marker advance is driven by tab stops, so wrapped lines can be aligned with the body text.

### Main Features

- List Type
  - **Bullets** / **Numbered List** / **None** ("None" removes the leading markers and the tab stops)
- Bullet Symbol
  - Choose from • - ● ○ ◎ ■ □ ◆ ◇
  - Each glyph brings its own default scale and body position (•/- place the body at 0.8x the font size)
- Number Style
  - **Numbers** / **Circled (white)** (1-20) / **Circled (black)** (1-20) / **ABC**
  - Circled numbers fall back to plain digits beyond 20, with a warning when you choose the style
  - "Zero padding" pads with leading zeros to the largest width (numbers style only)
  - "Start No." sets the first number (default: 1)
  - "Restart each frame" restarts numbering at the head of every selected frame
- Delimiter
  - None / . / ： / | (switches to "None" automatically when a circled style is chosen)
- Position (Tab Stops)
  - Adjust **Marker** (where the number sits) and **Body** (where the text starts), starting from font-size based defaults
  - Defaults are derived per type: numbers = 1.5/2.0x, ABC = 1.0/2.0x, bullets and circled = 1.2x
  - Alignment of the marker column: left / center / right (numbers and ABC only; numbers default to right, ABC to center)
  - Bullets and circled numbers use a single tab stop (the body position)
- Marker Format
  - Font family and style ("Japanese fonts only" narrows the list)
  - Scale (applied equally to horizontal and vertical) and baseline shift
  - Separate colors for the marker/number and the delimiter (click a swatch to open Illustrator's standard color picker)
- Paragraph Settings
  - Leading, space before and space after (start from the selection's current values; left blank = leave unchanged)
  - Leading is not written as a fixed value: the ratio to the font size is derived per paragraph and stored as the auto-leading amount (%), so the leading follows along if the font size changes later
  - "Justification" is chosen with icon buttons (left / center / right / justify with the last line left / justify all)
  - The default follows the text kind: left for point text, justified with the last line left for area text
  - "Align wrapped lines (hanging indent)" aligns the second and later lines with the body position
  - The indent value follows the body position automatically
- Reorder Lines
  - Select several rows in the list and move them to the top, up, down, or to the bottom
  - Sort all rows by name, by number, or by number descending (rows without a number go last)
- "Show Hidden Characters" toggles display of tabs and line breaks
- "Reset" clears scale, baseline shift, start number, color, space before/after, indent and tab stops at once
- Numeric fields step with the stepper buttons and arrow keys to the next whole number (1.5 → 2; Shift = next multiple of 10, Option = ±0.1)
- Dialog settings are remembered until you quit Illustrator and carried over the next time it opens (whether you close it with OK or Cancel)
- The dialog opens where it was last closed, and moves aside when it would cover the selected objects
- Automatic Japanese / English switching

### Workflow

1. Collect text frames from the selection (recursing into groups) and order them top to bottom (then left to right)
2. Snapshot the text, character attributes, paragraph settings and tab stops
3. Show the dialog and initialize it from the markers already present (settings used earlier in the same session take precedence)
4. On every change, reset the paragraph settings and tab stops to the snapshot, rebuild the leading markers from the snapshot text and apply them (a change that leaves the text as is does not rewrite it)
5. OK commits (what the preview shows is the result)
6. Cancel, or closing the dialog, restores the original state from the snapshot

### Not Supported

- No document open, nothing selected, or no text frame in the selection (a warning is shown and the script exits)
- Empty (whitespace-only) lines: they get neither a marker nor a number
- Line reordering: after committing it can only be undone through Illustrator's own undo; neither "Reset" nor Cancel restores the original order
- Character attributes such as composite fonts, OpenType features and character rotation: they are not part of what is restored when the body text is rebuilt

### Notes

Leading middle dots (・ ･ ·) and a hyphen (-) followed by a tab or space are stripped on run.
Hand-typed heads such as "1. " or "A) " are stripped too when a delimiter is present.
When a digit follows the delimiter, as in "12.5", the text is treated as body text and left intact.
Bullet and numbered lists made with Illustrator's Bullets and Numbering are turned into text markers (such as "•" plus a tab) with *Convert to Text* before the dialog opens. They therefore stay as text markers even if you cancel; use Illustrator's Undo to get the original list back.

### Update History

- v1.4.18 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.17 (2026-12-09) The dialog opens faster (no redrawing before it appears, the font list is not rebuilt, and the first preview is drawn once the dialog is open)
- v1.4.16 (2026-12-05) Bug fixes: in v1.4.15, clicking the marker/number or delimiter color swatch raised an error and the color could not be changed; in text whose paragraphs had different tab stops, Cancel did not bring back each paragraph's tab stops
- v1.4.15 (2026-12-05) Japanese UI: the title and list type now say 番号付きリスト. Corrected the Marker and Body tooltips to match what they do, and added tooltips to ABC, the line list and the sort buttons. The justification buttons now redraw reliably. Code cleanup (clearer names, merged duplicates, split long functions, fewer try blocks)
- v1.4.14 (2026-12-05) Bug fixes: Cancel did not undo line reordering and dropped the line-head markers; each reorder ate into the start of the body ("Note:", "1." and the like); lines such as "Mr. Smith" or "Q. Question" lost their first word as if it were a marker (hand-typed ABC is now a marker only in a run starting at A); Cancel left Illustrator bullet and numbered lists converted to text; circled numbering past 20 doubled on the next run and was formatted on the first digit only. Faster sorting of the font list and other lists
- v1.4.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.4.10 (2026-10-22) Moved the marker/number and delimiter colors in Marker Format below the baseline shift, side by side. Moved "Body" below "Marker" in Position (Tab Stops). Renamed "Align wrapped lines" to "Align wrapped lines (hanging indent)". Removed the "abc" number style (lowercase lines are detected as ABC)
- v1.4.9 (2026-10-22) Added *Space Before* to the paragraph settings. Space before/after now start from the selection's current values, so opening the dialog no longer resets them to 0. The "Reset" description now lists the start number and space before/after
- v1.4.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.7 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.4.6 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.4.5 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.4.4 (2026-09-29): Dialog opacity changed to 98%
- v1.4.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.2 (2026-09-28): Fixed tab stops, leading and other values being left unconverted, as if in pt, when the type unit was feet, yards or meters; inches now show as "in". The button row is now built with the shared part
- v1.4.3 (2026-09-29): The swatches now open Illustrator's standard color picker instead of the script's own dialog (the common-color presets are gone)
- v1.4.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.3.0 (2026-09-26): Supports Illustrator bullet and numbered lists: before the dialog opens they are turned into text markers with *Convert to Text*, so the current state is detected and the markers can be replaced. Switching between bullets, numbers and None now clears every tab stop before adding the new ones
- v1.2.2 (2026-09-21): Folded ColorPicker.jsx into the script, so it now runs on its own. Fixed the color picker not opening when the Marker/Number or Delimiter color swatch is clicked. CMYK swatches are now drawn in the same color as the picker shows
- v1.2.1 (2026-09-19): Now loads ColorPicker.jsx from `jsx/stroke-table/` (the copy in `jsx/text/` was retired)
- v1.2.0 (2026-08-18): Added justification buttons to Paragraph Settings (the default follows the text kind: left for point text, justify-last-line-left for area text). Leading is now applied as an auto-leading amount (%) instead of a fixed value. Fixed tab stops, indents and space-after not being restored when Cancel followed "Reset". Right-aligned the labels in Marker Format and Paragraph Settings. Added tooltips to "None", the bullet symbol panel and the circled number styles, and expanded the ones on "Start No." and "Reset". Dimming the Body position now dims its label and unit as well. Sped things up by no longer rebuilding the line list on every preview and by reusing the Japanese-font keyword table. Unified the dialog margins and spacing. Preview updates are now deferred while typing or stepping through tab stop / scale values, and applied once the input settles
- v1.1.1 (2026-06-10)
- v1.0.0 (2026-05-30)
