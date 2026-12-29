# Create guides from the selected objects

[![Direct](https://img.shields.io/badge/Direct%20Link-CreateGuidesFromSelection.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CreateGuidesFromSelection.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CreateGuidesFromSelection.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script to create guides from selected objects in Illustrator.
- Flexible dialog UI to specify top, bottom, left, right, and center guides.

![](https://www.dtp-transit.jp/images/ss-756-962-72-20250712-220853.png)

### Main Features

- Target the "Artboard" or the pseudo "Canvas"
- Extend guides beyond the artboard, or offset them from the target
- Use preview or geometric bounds
- Temporary outlining and appearance expansion for text objects
- Destination: the same layer as the selection, or the "_guide" layer
- "_guide" layer management and guide removal option
- Live preview (existing guides are hidden while it is shown)
- Supports clip groups and multi-selection

### Workflow

- Configure options in dialog (the live preview follows every change)
- Get the bounding box of the target (selection / artboard / canvas)
- Draw guides
- Temporarily outline and expand appearance for text, then restore
- Lock the "_guide" layer when the guides are drawn there

### Update History

- v1.10.12 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250711): Initial version
- v1.1 (20250711): Multi-selection & clip group support, offset & bleed features, text outline support
- v1.2 (20250711): Added appearance expansion, UI improvements, enhanced error handling
- v1.3 (20250712): Code refactor and radio button visibility toggle
- v1.6 (20250712): refactored code, added radio button visibility toggle feature
- v1.6.1 (20250712): Minor adjustments
- v1.6.2 (20250712): Unit settings
- v1.8.0 (20250802): UI cleanup, wording and tooltip adjustments
- v1.9.0 (20260628): Live preview, structured localization, existing guides hidden during preview
- v1.9.1 (20260803): Added the "Destination" panel (selection layer / "_guide" layer), added "Group the guides to draw", reworded the per-object option, dimmed the margin field for center-only guides, fixed bounds for mixed text and object selections, internal refactoring
- v1.10.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.10.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.10.2 (20260928): The button row is now built with the shared part. Clip groups are now measured by their mask
- v1.10.3 (20260929): Dialog opacity changed to 98%
- v1.10.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.10.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.10.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.10.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.10.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.10.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.10.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.10.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

