# Reset rotation, shear, scale and aspect ratio

[![Direct](https://img.shields.io/badge/Direct%20Link-ResetTransform.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/transform/ResetTransform.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ResetTransform.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Safely resets rotation, shear, scale and aspect ratio on placed images, text, rectangles (paths), clip groups and straight paths.
- The bounding box is reset and the item is moved back to its original center, so its apparent position never changes.

### Main Features

- **Placed images / raster**: reset rotation, shear, aspect ratio (matching the smaller axis to the larger one, as a rounded integer percentage), flip (vertical / horizontal) and scale (a given percentage, with a 20% floor), individually or together.
- **Text**: reset rotation, shear, the horizontal / vertical scale (to 100%) and tracking (to 0).
- **Rectangles (four-point paths)**: when the path sits 0.5–44° off an axis, snap it to the nearest axis by the smallest possible rotation.
- **Straight lines (two-point paths)**: the same rule, snapping to the nearest axis (0° or 90°).
- **Clip groups**: reset rotation and flip on both the placed image and the mask path, and apply the uniform-scale delta derived from the placed image to both of them at once.
- **Selection handling**: groups and compound paths are traversed recursively to collect targets. When an object inside a clip group is selected, the topmost clip group is processed once instead.
- **UI**: two columns, one panel per target type, hotkeys (S = scale, F = flip), a numeric scale field (∧∨ buttons and arrow keys step to the next whole number, Shift to the next multiple of 10), and remembered dialog position and opacity.

### Process Flow

1. Check the document and the selection, collecting targets from inside groups and compound paths, and dim the panels that do not apply
2. Choose the operations in the panels and click Reset
3. Each handler applies its transform, resets the bounding box, and moves the item back to its original center
4. Restore the selection that was active when the script started

### Notes

- Rectangles and straight lines are corrected only when they sit **0.5–44°** off an axis. A deliberate angle such as 45° is left alone.
- A rectangle is returned to the nearest axis by the **smallest** rotation, so its width and height are never swapped.
- Clip groups are judged from their placed image. **A clip group with no placed image (vector artwork only) is not a target**, and if nothing else qualifies you get "No resettable objects are selected."
- Resetting the text ratio and tracking applies to the whole text frame.
- Compound paths are corrected per subpath, so a compound path made of several subpaths can end up distorted.
- The scale value is rounded to an integer percentage and raised to 20% when it falls below that.

### Acknowledgements

Noriaki Fujita

### Update History

- v1.7.16 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.15 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)
- v1.7.14 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.7.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.7.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.8 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.7.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.7.6 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.7.5 (20260930): Dropped the script's own rightward shift of the dialog on first open. Button rows with only right-side buttons are now centered
- v1.7.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.7.3 (20260929): Dialog opacity changed to 98%
- v1.7.2 (20260928): The button row is now built with the shared part. Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.7.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.7.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.6.1 (20260911): Fixed rectangle correction to use the smallest rotation (width and height are no longer swapped), fixed Shift+Down stalling on multiples of 10, fixed very small scales collapsing to 0%, and clip groups without a placed image are now reported as not resettable; internal cleanup (merged duplicate logic, split the dialog builder, revised naming, added JSDoc)
- v1.6.0 (20260708): Dropped the 0.1 arrow-key step in favour of integers only, lowered the scale floor to 20%, widened the rectangle rotation correction to 44° and added a bounding-box reset, restored the original selection after running, and added a guard for when no document is open
- v1.5.1 (20260708): Internal cleanup (IIFE, a shared localization helper with categorized LABELS, a shared `setupPanel` helper, removal of dead code, clearer variable and function names); behaviour matches v1.5
- v1.5 (20250818): Added flip (vertical / horizontal)

### Article

https://note.com/dtp_tranist/n/n52f6b645bc70

### Script info

- Version: v1.7.9
- Last updated: 2026-10-04
