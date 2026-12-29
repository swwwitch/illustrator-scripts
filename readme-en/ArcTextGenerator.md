# Convert the selected text into arched type on a path

[![Direct](https://img.shields.io/badge/Direct%20Link-ArcTextGenerator.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/ArcTextGenerator.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArcTextGenerator.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that generates an arc-shaped path sized to the selected point text / path text and converts it into type on a path.
- The curve depth, direction, and Type on a Path effect are set in a dialog, with live preview.
- The generated arc path has no fill and no stroke (invisible), so only the text is visible.

### Main Features

- **Curve:** slider (0-100, default 50) for the arc depth. 0 is almost straight; 100 gives the roundest curve
- **Direction:** the direction the arc bulges — Up (default) or Down
- **Fit to path width:** None (default) / Font size / Tracking
  - Font size: change the font size so the text reaches both path endpoints (shrinks in 0.1 pt steps, growing first when needed)
  - Tracking: keep the font size and adjust letter spacing with a coarse pass followed by a fine pass
- **Effect:** Type on a Path effect — Rainbow (default) / Skew / 3D Ribbon / Stair Step / Gravity
- **Tracking:** when the checkbox is on, adds the given value to the existing tracking (-100 to 500; the stepper buttons on the left or the arrow keys step by 1, Shift to the next multiple of 10). Turning it off resets it to 0. Dimmed while "Fit to path width: Tracking" is selected
- **Preview:** on by default. Shows a temporary result while enabled; turning it off or cancelling restores the original
- Paragraph justification is always centered
- Automatic Japanese / English UI, with tooltips on every option

### Workflow

1. Collect point text / path text from the selection (recursing into groups)
2. Measure the real text size via temporary outlines and create a straight path along the baseline
3. Bend the straight path into an arc by moving its Bézier handles, create the type on a path, and duplicate the original text ranges
4. Apply center justification, tracking, and the effect, then fit to the path width with the chosen method (any path selected together with the text is removed)

### Not Supported

- No open document
- Selections containing no point text or path text (area type is not a target)
- Empty text, or text whose lines / text ranges cannot be read
- Fitting is skipped for text on closed paths and for locked, hidden, or non-editable text

### note

- Original idea: Toshiyuki Takahashi (@gautt) https://note.com/gautt/n/n92f6faeda048

### Update History

- v1.2.13 (2026-12-30) Fixed the preview staying and the original text remaining hidden after closing with Esc, results shifting vertically depending on the position on the artboard, paths selected with the text being deleted even when the conversion failed, paths inside groups being deleted as well (only directly selected paths are removed now), temporary copies left behind when measuring failed, and the tracking field not accepting a leading "-"
- v1.2.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.2.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.2.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.2.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.2.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.2.3 (20260929): Dialog opacity changed to 98%
- v1.2.2 (20260928): The button row is now built with the shared part
- v1.2.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.0 (20260519): Public release
