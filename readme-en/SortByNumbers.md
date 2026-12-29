# Sort groups by the numbers in their text and align them

[![Direct](https://img.shields.io/badge/Direct%20Link-SortByNumbers.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/sort/SortByNumbers.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SortByNumbers.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that extracts numbers from text inside groups, sorts groups based on those numbers, and arranges them vertically.
- Supports grouping by font info and sorting in ascending, descending, or random order.

### Main Features

- Extract numbers from text (ignores commas, supports decimals)
- Group and sort by font name
- Ascending, descending, or random sorting options
- Choose spacing mode: fit or custom value
- Japanese and English UI support

### Process Flow

1. Select group objects containing numbers
2. Configure font, sort order, and spacing in dialog
3. Sort and arrange groups vertically
4. Adjust overall position to original start point

### Update History

- v1.2.13 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250615): Initial version
- v1.1.0 (20250616): Added radio button state retention
- v1.2.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.2.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.2 (20260928): The spacing unit now follows the ruler-unit preference (rulerType). H, feet, yards and meters convert correctly, and inches show as "in"
- v1.2.2 (20260928): The button row is now built with the shared part
- v1.2.3 (20260929): Dialog opacity changed to 98%
- v1.2.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.2.5 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.2.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.2.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.8 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.2.9 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.10 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.11 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.12 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

