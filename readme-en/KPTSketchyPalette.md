# Give the selection a hand-drawn, sketchy look

[![Direct](https://img.shields.io/badge/Direct%20Link-KPTSketchyPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/KPTSketchyPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/KPTSketchyPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Applies randomized transformations to the selected objects for a hand-drawn / sketchy look.
- Supports fill/stroke splitting, round corners, offset path, Roughen (fine / coarse) and grouping.
- Everything is applied as a live effect, so it stays editable and removable afterwards.
- Runs as a persistent palette, so the document stays usable while it is open.

### Usage

1. Run the script to show the palette.
2. Select objects and adjust the panels (the result is rebuilt on every change).
3. Press Reroll to draw new random values; just leave it as is to keep it.
4. Leaving the palette, or closing it (X / Esc), finalizes the current result.

### Panels

| Panel | Contents |
| --- | --- |
| Apply to | Whether to process group items individually, split fill and stroke, and group the split pair |
| Random transform | Ranges for scale, move and rotate |
| Corners & Offset | Corner radius and offset amount |
| Roughen: Fine | Adds fine jitter to the outline for a pen-drawn look |
| Roughen: Coarse | Warps the outline on a larger scale to distort the shape itself |

### Notes

- Round corners, offset and move use the ruler unit (rulerType) in effect when the palette opened (reopen the palette after changing it).
- The three Random transform fields are plus-minus ranges; the `±` in the unit label marks them as such.
- Roughen: Fine and Roughen: Coarse are both the Roughen effect. Its Points option is pinned to
  Smooth, so the two differ only in size and detail.
- Effect order: Round Corners -> Offset Path -> Transform -> Roughen (Coarse -> Fine).
- Offset Path is applied twice, negative first and then positive.
- Only objects having both a visible fill and a visible stroke can be split.
- Groups are expanded into their children when "Process group items individually" is on.
- Clipping paths are excluded from processing.
- Negative entries are clamped to 0 and detail fields are rounded to an integer of at least 1;
  the field itself is rewritten so it shows the value that is actually applied.
- Input that is not a number (`3abc` and the like) is not applied, and the status line says so.
- The effects are applied to a duplicate of the selection while the originals are hidden for the moment.
  Changing a value or recalculating drops the duplicate and starts again from the originals
  (app.undo() is not used, so nothing the user did in the document is reverted).
- When the palette loses focus or is closed, the result is finalized and the hidden originals are deleted.
  Changing a value after that applies the effects on top of the result.
- Changing a value after a timeout never applies the effects twice.

### Implementation notes

- A palette's app object loses its document connection, so every DOM operation lives in a
  worker function and is delegated to the main engine through BridgeTalk.
- Worker functions are concatenated with toString(), encoded with encodeURIComponent and
  sent as eval(decodeURIComponent(...)).
- Worker functions must avoid line comments and must terminate every statement with a semicolon.
- The palette reference is kept on `$.global` so the persistent engine holds it between runs.
  A function-scoped `var` is hoisted as `undefined`, so the common
  `var x = (typeof x !== "undefined") ? x : null` idiom can never carry a value over.

### Article

[Give artwork a hand-drawn, slightly rough look with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/na808bac430d9)

### Changelog

- v1.3.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.3.11 (2026-12-15) With text selected using the Type tool, the palette now shows "Please select an object." (it used to finish without doing anything). Changing the ruler unit after opening the palette no longer makes the shown unit and the conversion disagree (the unit at opening time is kept).
- v1.3.10 (2026-12-15) Rebuilding after a value change no longer uses app.undo(), which could revert edits made in the document; the effects now go on a duplicate of the selection while the originals are hidden. Leaving or closing the palette finalizes the result and deletes the hidden originals. Changing a value after a timeout no longer applies the effects twice
- v1.3.9 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.3.8 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.3.7 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.6 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.5 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.3.4 (2026-10-07) Updated the stepper part to the latest version. Tooltips now describe the arrow keys as they actually behave, and errors read "Error: details"
- v1.3.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.2 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.3.1 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.3.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten).
- v1.2.3 (2026-09-26) Renamed the file from `KPTSketchy.jsx` to `KPTSketchyPalette.jsx`.
- v1.2.1 (2026-09-05): Keep the palette reference on `$.global` so a re-run reliably closes the
  previous palette, revise the automatic undo after a timeout or a failed send, validate and
  normalize numeric input, revise the UI wording (Roughen panel names, Reroll and others),
  and clean up naming and code structure
- v1.2.0 (2026-07-22): Turned into a persistent palette, DOM work delegated to the main engine
  through BridgeTalk, rebuilt as a two-column UI
- v1.1.0 (2026-04-14): Added Transform (scale / move / rotate) and Offset Path
- v1.0.0 (2026-04-14): First release

---

### Script info

- Version: v1.3.12
- First release: 2026-04-14
- Last updated: 2026-10-10
