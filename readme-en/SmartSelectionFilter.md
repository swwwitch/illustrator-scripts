# Filter the selection by condition

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartSelectionFilter.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/SmartSelectionFilter.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartSelectionFilter.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that narrows down the current selection, keeping only the text frames and paths that match the chosen conditions.
- Conditions cover text kind, paragraph alignment and font, plus path open/closed state and fill / stroke status.
- Every checkbox change is reflected on the canvas without closing the dialog.
- Cancel restores the selection and visual state from before the script ran.

### Main Features

- "Text" panel: Point Text / Area Text / Path Text (each shown with its count)
- "Alignment" panel: Left / Center / Right (disabled when no text kind is checked)
- "Font" panel: lists every font used in the selection so it can be filtered per font (with counts; empty when no text is present)
- "Path" panel: Open Path / Horizontal Line / Vertical Line (open paths whose height or width is nearly zero are treated as horizontal / vertical lines)
- "Closed Path" panel: Fill Only / Stroke Only / Fill and Stroke
- "Quick Select" panel: Text / Stroke Only / Fill Only in one click. Changing the detailed options keeps these checkboxes in sync automatically
- "Selection Scope" panel: Selected objects only / Include objects inside groups (switching it also updates the counts)
- "Non-target Objects" panel: Do Nothing / Hide / Opacity (0–100% slider, current value shown in the radio label). The slider is enabled only while Opacity is chosen
- Option (Alt) clicking a checkbox sets every checkbox to the same state at once
- Button to toggle between Outline and Preview display mode (the original mode is restored on exit)
- Automatic Japanese / English UI

### Workflow

1. Check that a document is open and something is selected, then store the selection as an array
2. Walk the selection (recursing into groups when "Include objects inside groups" is chosen) and count items per kind, alignment, font and path state
3. On each option change, recompute the selection and the non-target display state and apply it to the canvas immediately
4. Commit the current selection with OK, or restore the original selection and visual state with Cancel

### Not Supported

- No open document, or nothing selected
- Objects other than text frames and paths (group contents are processed recursively, but groups themselves never remain selected)
- Closed paths with neither fill nor stroke
- Clipping mask paths of clip groups

### Article

[Select only text or only paths from the current selection with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/n6203a03662d8)

### Update History

- v1.1.8 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0: Initial release
- v1.0.2 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.3 (2026-09-28): The button row is now built with the shared part
- v1.0.4 (2026-09-29): Dialog opacity changed to 98%
- v1.1.0 (2026-09-29): Added the "Selection Scope" panel (Selected objects only / Include objects inside groups). Clipping mask paths are now excluded. Merged SmartSelectionFilterSimple.jsx
- v1.1.1 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.1.2 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.3 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.4 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.5 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.6 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.7 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

