# Import a graphic style and apply it

[![Direct](https://img.shields.io/badge/Direct%20Link-ImportAndApplyGraphicStylePalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/ImportAndApplyGraphicStylePalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ImportAndApplyGraphicStylePalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Convert point text, path text, or text + shape into area type while preserving appearance.

Flow:

1. On launch, show the resident palette (size adjustment On/Off with width% / height%, and a graphic-style choice: original appearance / a loaded style). Run via the "Convert" button; the palette stays open.
2. Before converting, prepare the graphic style to apply ("original appearance" = register the selected text's appearance temporarily; a loaded style = import from the AI file picked via "Load").
3. Point / path text → area type at the measured real size (scaled by the width/height ratios when size adjustment is On).
   Text + rectangle → duplicate the rectangle into an area-type frame and fill it with the text.
4. Button background (text-only "On" / text + rectangle; only when no external style is used) → add two fills via New Fill + a rectangle shape effect.
5. Apply the prepared graphic style to the converted area type (remove only the temp "original appearance" style; keep imported external styles).
6. Justification and vertical alignment are always centered.

### Notes

- Only a rectangle (axis-aligned, straight corners) can serve as the text + shape frame. If the only shape selected is a non-rectangle closed path, the script alerts and aborts.
- Text + shape processes a single pair only (the first text + the first rectangle).
- Frame size is based on the real size measured via duplicate → expand appearance → create outlines.
- "Only those used in the document" finds the used styles by deleting the unused ones and undoing (a script cannot read which style an object uses). Building that list therefore marks the document as changed. You are told if any style did not come back.
- Vertical centering and graphic-style registration use dynamic actions that are loaded temporarily and removed automatically on exit, so nothing is left behind in the Actions panel.

### Supported selections

① Text only
- Point text … measured directly and converted to area type
- Path text … first detached into point text internally (workerDetachPathText), then converted through the same path
- With a multiple selection, each is converted individually

② Text + rectangle
- Text (point / path) + a rectangle (axis-aligned, straight corners)
- The rectangle is duplicated into the area-type frame and filled with the text
- Only a single pair is processed (the first text + the first rectangle)

### How the options behave

| | Size ratio | Button background (2 fills + rectangle effect) |
|---|---|---|
| Text only · On | Yes (e.g. W×1.2 / H×1.6) | Yes |
| Text only · Off | 1× | No |
| Text + rectangle | — (rectangle size wins) | Yes |

- The button background adds two fills via New Fill and reshapes them with the rectangle shape effect. Fill colors are not set (the added fills keep their defaults).
- When a loaded style is chosen, the style defines the appearance, so no button background is added. A style missing from the current document is not applied; you are told instead (Reload re-imports it from the remembered AI file). Using a style after switching to another document reloads the list and asks you to choose again. The source file and its style names are remembered in Folder.userData/illustrator-scripts/TextWithShapeToAreaTypeStyles.json (shared with TextWithShapeToAreaType; the former styles_for_TextWithShapeToAreaType.txt is read once).

### Script info

- Version: v1.4.15

### Update History

- v1.4.15 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.14 (2026-12-15) Applying or converting with a style after switching to another document now reloads the style list and tells you, instead of applying another style with the same name or converting without the style. Fixed path text being replaced before the alert when path text and a non-rectangle shape were selected. Importing, building the "used only" list and converting are now sent without waiting, so a long run is no longer treated as a failure (nothing else is sent until it finishes). You are now told when styles removed temporarily for the "used only" list could not be restored. Objects and layers pasted while importing are no longer left behind when Paste Remembers Layers is on
- v1.4.13 (2026-12-15) Failures in converting, applying, importing or deleting unused styles (missing style, still busy, late reply, some items not converted) are now reported. A failed conversion leaves no empty frame and keeps the original text. While editing text you are asked to select objects. The temporary action sets now have a script-specific prefix, so action sets with the same name are no longer unloaded
- v1.4.12 (2026-12-15) While a reply is late (after a timeout) nothing more is sent; pressing again could run the operation twice
- v1.4.11 (2026-12-15) Fixed an open document being closed without saving when it was chosen as the file to import (an alert now asks you to close it first). The source file is now closed and the original document reactivated even when importing fails
- v1.4.10 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.4.9 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.8 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.7 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.4.6 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.4.5 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.4 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.4.3 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.4.2 (2026-10-01) The button row at the bottom of the style panel now uses the shared part. Unified the window and panel margins and spacing with the shared layout part
- v1.4.1 (2026-09-28) Temporary action files now go to Folder.temp, and the action set and temporary file are cleaned up even on failure. Temporary actions on the BridgeTalk side now use the shared part. Settings are now saved through the shared part (stored in Folder.userData/illustrator-scripts/TextWithShapeToAreaTypeStyles.json).
- v1.4.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten).
- v1.3.2 (2026-09-26) Renamed the file from `ImportAndApplyGraphicStyle.jsx` to `ImportAndApplyGraphicStylePalette.jsx`.
