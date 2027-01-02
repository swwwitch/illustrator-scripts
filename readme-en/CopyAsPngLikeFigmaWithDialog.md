# Copy the selection to the clipboard as PNG

[![Direct](https://img.shields.io/badge/Direct%20Link-CopyAsPngLikeFigmaWithDialog.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/CopyAsPngLikeFigmaWithDialog.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CopyAsPngLikeFigmaWithDialog.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that rasterizes selected objects at high resolution and copies them as a PNG-like bitmap to the clipboard.
- Allows configuring resolution, background color, anti-aliasing, and margin via a dialog at runtime.

### Main Features

- Selectable resolution (dpi) from 72 to 1200
- Choose background color (transparent, white, black)
- Toggle anti-aliasing on/off
- Set margin
- Japanese and English UI support

### Process Flow

1. Select target objects
2. Configure settings via dialog
3. Duplicate to temporary layer, rasterize and resize
4. Copy to clipboard
5. Delete temporary objects and restore selection

### Update History

- v1.1.9 (2027-01-02): The dialog now shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.1.8 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250502): Initial version
- v1.0.1 (20250603): Refined labels and scaling adjustments
- v1.1.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.2 (20260929): Dialog opacity changed to 98%
- v1.1.3 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.1.4 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.1.5 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.6 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.7 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
