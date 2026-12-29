# Reset the rotation of the selection to 0 degrees

[![Direct](https://img.shields.io/badge/Direct%20Link-ResetRotation.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/transform/ResetRotation.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ResetRotation.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that levels the apparent rotation of the selected objects back to horizontal (0°).
- Targets text, placed / embedded images, and rectangles (paths).
- When an image sits inside a clipping group, the parent (host) that actually carries the rotation is detected automatically.
- Vertical text is skipped, and objects that are already nearly horizontal (within the tolerance) are left untouched.

### Main Features

- "Objects to Level" panel: Text / Placed-Embedded Image / Rectangle (Path) checkboxes (all ON by default)
- "Clipping Group" checkbox: when ON, the clip group itself is rotated (scope is fixed to Topmost and cannot be changed from the UI)
- "Reset Character Scale" in the "Text" panel: resets the character horizontal / vertical scale to 100% (ON by default)
- "Level Tolerance" in the "Correction Options" panel: numeric threshold (clamped to 0.01–10°, default 0.1). The stepper buttons (∧∨) and arrow keys step to the next whole number (1.5 → 2), Shift to the next multiple of 10, Option by ±0.1
- Rotation angle is estimated from the transformation matrix, falling back to path vertices (first segment) for paths
- Mirrored transforms (negative determinant) are taken into account when deciding the rotation direction
- Rotation is applied about the object center (Transformation.CENTER), followed by a per-item "Reset Bounding Box"
- Each host is processed only once even when several selected items resolve to the same host
- Automatic Japanese / English UI

### Workflow

1. Recursively traverse the selection and collect text, images and rectangles by type
2. Estimate the rotation angle from the matrix (or path vertices) and skip anything inside the tolerance as already level
3. Rotate by the required angle about the object center, accounting for mirrored transforms
4. Immediately select the rotated item, run "Reset Bounding Box", then restore the previous selection

### Not Supported

- No open document, or nothing selected
- Vertical text (checked only for text frames outside clipping groups)
- Paths that are not closed 4-point shapes (they are not treated as rectangles)
- Objects already horizontal within the tolerance
- The mask path itself while clipping-group mode is on
- Objects that cannot be rotated because they are locked or hidden (exceptions are suppressed and the item is skipped)

### Update History

- v1.4.15 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250815): Initial release
- v1.1 (20250815): Added the tolerance UI and arrow-key increments, clipping-group rotation, mirrored image handling, and per-item Reset Bounding Box after rotation
- v1.2 (20250815): Fixed clip scope to "Topmost" and removed scope selection from the UI
- v1.3 (20250815): Added the text frame aspect-ratio option
- v1.3.2 (2026-09-27): Added a colon to the "Level Tolerance" label, corrected tooltips and English labels to match the actual behavior, and showed alerts in the UI language only; code cleanup
- v1.4.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.4.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.2 (2026-09-28): The button row is now built with the shared part
- v1.4.3 (2026-09-29): Dialog opacity changed to 98%
- v1.4.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.4.5 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Removed the hand-written dialog centering; the shared part now handles the position. Unified the window and panel margins and spacing with the shared layout part
- v1.4.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.4.7 (2026-10-03): The number field now shows its unit inside; removed the unit from the label
- v1.4.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.9 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.4.10 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.4.11 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.13 (2026-12-03) Fixed the script name and version not showing at the bottom left
- v1.4.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

