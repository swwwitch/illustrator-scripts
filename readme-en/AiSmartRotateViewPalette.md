# Switch the view rotation and the constrain angle

[![Direct](https://img.shields.io/badge/Direct%20Link-AiSmartRotateViewPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/AiSmartRotateViewPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSmartRotateViewPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

## Overview

A palette for checking and changing both the active view rotation and the "constrain angle" preference (the angle used while the Shift key is held).

With "Link to view rotation" on, working with the view rotated 30 degrees automatically seeds the constrain angle with the same 30 degrees, so the view and operation angles match for easier work.

You can also read the angle of a selected object and rotate the view to it, or rotate the selection to match the view rotation.

## Features

- **Active view rotation angle**
  - Shows the current rotation angle
  - Slider for -180° to 180° (the display updates while dragging; the view is rotated on release)
  - Hold Shift while dragging to snap to 15° steps
  - [Reset] returns only the view rotation to 0° (dimmed when it is already 0°)
- **Constrain angle**
  - Set it with the number field (the stepper buttons (∧∨) or ↑↓ step to the next whole number, e.g. 1.5 → 2; Shift to the next multiple of 10; Option by ±0.1) or the slider
  - The slider updates the field while dragging and applies the preference on release (15° steps with Shift)
  - [Change value] applies the field value to the preference
  - With "Link to view rotation" on, the same angle is applied automatically whenever the view rotation changes
  - [Reset] returns only the constrain angle to 0° (dimmed when it is already 0°)
- **Selected object**
  - Shows the selected path's angle (slope of the line between the first two anchor points)
  - [Rotate view to match selection]
  - [Rotate selection to match view] (dimmed while the view rotation is 0°)
  - [Reset selection rotation] (undoes the accumulated rotation stored in the `BBAccumRotation` tag, then removes the tag)
- **Reset**
  - [Reset text tilt] (runs `transform/ResetTransform.jsx`)
  - [Reset image tilt] (runs `transform/ResetRotation.jsx`)
- A [Refresh] button, plus an automatic refresh whenever the palette becomes active
- Japanese / English UI

## How to use

1. Open a document.
2. Run `AiSmartRotateViewPalette.jsx` to show the palette.
3. Use the sliders and buttons to adjust the view rotation, the constrain angle, and the selected object's angle.
4. Keep the palette open while you work. Changes made in Illustrator itself are picked up when you click the palette to activate it or press [Refresh].

## About the constrain angle

The constrain angle is the Preferences > General setting that defines the base angle for moving, rotating, and drawing while the Shift key is held.

Illustrator stores the actual constraint direction in `constrain/sin` and `constrain/cos`, so this script writes all three values, including `constrain/angle` (which is what the Preferences dialog displays). Writing `constrain/angle` alone does not affect the constraint behavior.

## Notes

- Because this is a palette (persistent window), DOM access (reading the view rotation, applying the preference, and so on) is delegated to the main engine via BridgeTalk on each action.
- [Reset text tilt] and [Reset image tilt] run scripts in the `jsx/transform` folder of the same repository, so keep the folder structure intact.

## Script info

- Version: v1.1.12
- First release: 2026-06-05
- Last updated: 2026-10-10

### Update History

- v1.1.12 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.11 (2026-12-15) [Reset selection rotation] now finds the `BBAccumRotation` tag even when it is not the first tag, and removes it after restoring, so a second click does not rotate back again. External scripts now run even when their path contains ' or \. Fixed the display sometimes going back to an old angle when a slider was moved right after the palette came to the front.
- v1.1.10 (2026-12-15) Fixed a quick double click on Rotate Selection to Match View and similar buttons running twice and rotating by twice the angle (nothing more is sent until the result arrives)
- v1.1.9 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.1.8 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.7 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.6 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.5 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.1.4 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.3 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.1.2 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.1 (2026-09-29) Esc now closes the palette (also while typing)
- v1.1.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.0.2 (2026-09-26) Renamed the file from `AiSmartRotateView.jsx` to `AiSmartRotateViewPalette.jsx`.
