# Create a linear gradient starting from the current fill

[![Direct](https://img.shields.io/badge/Direct%20Link-GradientFromFill.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/GradientFromFill.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/GradientFromFill.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Creates a linear gradient on the selected filled objects, starting from their original fill color.

### Features

- Solid objects use their own fill color as the start
- For a single object already filled with a gradient, the start color is chosen from its stops, excluding black, white and transparent
- End color selectable as black, white, transparent, complementary or tint
- Angle selectable as 0, 30, 45, 60 or 90 degrees
- Separate gradients, reversing and preview are supported

### Usage

1. Select the objects.
2. Run the script.
3. Set the start color, end color and angle, then click OK.

### Notes

- With several objects selected, the whole start-color panel is disabled.
- Cancelling restores the original fill. The original fill and selection are also restored if the preview throws.
- Compound paths, objects nested in groups, and objects inside clipping groups are all handled.

### Update History

- v1.1.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.0
- v1.1.2: The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.3: The button row is now built with the shared part
- v1.1.3: Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.1.4: Dialog opacity changed to 98%
- v1.1.5: Fixed an error when running with characters selected by the Type tool
- v1.1.7 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.6 (2026-10-01) The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.1.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.9 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.10 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.11 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.13 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)

