# Move, duplicate, flip and rotate from a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-QuickTransformPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/transform/QuickTransformPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/QuickTransformPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A persistent palette that moves/duplicates and flips/rotates the selection immediately on an icon click (no preview, no Apply button).

- Move / duplicate: click an Up / Left / Right / Down arrow icon to move in that direction; Option-click to duplicate. The center button of the cross does not move — it duplicates the selection in place at the same coordinates (the copies become the new selection)
- Flip & rotate: icon buttons flip horizontally/vertically and rotate 90° (CCW/CW), applied immediately; Option-click duplicates before transforming; a slider at the bottom of the panel (-180 to 180°, 15° steps / Shift+drag for 90° steps) rotates by an arbitrary angle, with a numeric readout to its left showing the current angle (returns to 0° on release); a 9-axis (3x3) widget to the right of the icons sets the pivot
- Options (Margin / Preview bounds; applied to both move-duplicate and flip-rotate)
	- Margin: extra gap added after the transform, away from the anchor (unit follows the ruler); ignored for flip/rotate when the 9-axis anchor is centered
	- Preview bounds: uses the visible bounds (including stroke/effects) for size and pivot
- Keyboard: Esc closes the palette; the Margin field steps to the next whole number with the stepper buttons on its left or ↑↓ (1.5 → 2; Shift = next multiple of 10, Option = ±0.1). Directional move/duplicate is by icon click only

DOM work (selection, move, duplicate, flip, rotate) is delegated to the main engine via BridgeTalk.

### Update history

- v1.4.15 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.4.1 (20260928): The 3×3 reference point picker now uses the shared part
- v1.4.2 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.4.3 (2026-10-03): Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.4.4 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.5 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.4.6 (2026-10-29) With the ruler unit set to Ha (H), unit labels now read "H" instead of "Q" (unit handling unified)
- v1.4.7 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.4.8 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.9 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.10 (2026-12-03) Fixed the script name and version not showing at the bottom left
- v1.4.11 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.4.12 (2026-12-15) Fixed the rotation slider drifting the pivot every 15° when the anchor point is not the center. The margin is now added once on release instead of at every 15° step
- v1.4.13 (2026-12-15) While a reply is late (after a timeout) nothing more is sent; pressing again could move, duplicate or rotate twice
- v1.4.14 (2026-12-15) The palette now tells you when nothing is selected or the change failed (it used to look as if nothing happened), and how many objects could not be changed. A Margin entry such as "2+3" that was not committed yet is now calculated before it is used

### Script info

- Version: v1.4.15
