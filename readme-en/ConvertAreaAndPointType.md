# Convert between point/path type and area type

[![Direct](https://img.shields.io/badge/Direct%20Link-ConvertAreaAndPointType.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/ConvertAreaAndPointType.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ConvertAreaAndPointType.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that converts point text / path text → area type (forward) or area type → point text (reverse), choosing the direction automatically from the selection.
- The forward conversion keeps the original appearance; the reverse conversion can keep the original frame size.
- Both directions share one dialog (title "Convert Text") showing a summary of the current selection and the Keep / Don't-keep style choice.

### Main Features

- **Selection**: summarizes the current selection by type, e.g. "Point text ×2"
- **Style: Keep** (default) / **Don't keep** — the meaning differs per direction, clarified by tooltips
  - Forward · Keep: register the source text's appearance (fill / stroke / effects) as a temporary graphic style and apply it after conversion (the temp style is removed afterwards)
  - Forward · Don't keep: transfer only the text, applying no graphic style
  - Reverse · Keep: leave the converted look as-is; no extra processing
  - Reverse · Don't keep: add two fills plus an absolute-size (width A × height B) "Convert to Shape: Rectangle" effect as a button-like background
- The frame size is based on the real size measured via duplicate → expand appearance → create outlines
- The forward conversion centers the text both horizontally and vertically, and carries over auto-kerning and mojikumi settings
- Path text is first detached into point text (keeping per-character attributes and justification), then converted through the same path
- Vertical centering and graphic-style registration use temporary dynamic actions that are unloaded on exit, so nothing is left behind in the Actions panel
- If nothing could be converted, the script alerts with the reason instead of exiting silently
- Automatic Japanese / English UI

### Workflow

1. If the selection contains area type, run the reverse conversion; otherwise run the forward conversion
2. Review the selection summary in the shared dialog and choose whether to keep the style (Cancel aborts)
3. Forward: create a rectangle at the measured size → convert it to area type → transfer contents, font, kerning, and mojikumi, then center (applying the temp graphic style when "Keep")
4. Reverse: read the original frame size → convert to point text (recovering the converted frame by a temporary marker name) → add the rectangle background when "Don't keep"
5. Select the resulting objects and finish

### Not Supported

- No open document
- Nothing selected, or a selection containing no text
- Non-text objects (counted as "Non-text" in the summary but not converted)
- With a multiple selection, each item is converted individually

### Update History

- v1.0.13 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.11 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.10 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.9 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.7 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.0.6 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.0.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.0.4 (20260929): Dialog opacity changed to 98%
- v1.0.3 (20260928): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure. The button row is now built with the shared part
- v1.0.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.0 (20260702): Initial release. Converts point / path text ⇔ area type depending on the selection. A shared "Convert Text" dialog shows the current selection and a Keep / Don't-keep style choice. Forward: area type at the appearance-expanded measured size. Reverse: point text (Don't keep adds two fills plus an absolute-size rectangle background). Vertical centering and graphic-style registration use temporary dynamic actions
