# Reorder the stacking order by position or Z index

[![Direct](https://img.shields.io/badge/Direct%20Link-ZIndexSorter.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/sort/ZIndexSorter.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ZIndexSorter.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Reorders the stacking order of objects by position (X/Y) or by Z index
- Sorts in ascending, descending or random order

### Main Features

- The sort axis and order are chosen in a dialog
- Cancelling restores the original order
- Japanese and English localization

### Process Flow

- Collect the selected items
- Read the sort axis and order from the dialog
- Sort, then restack the items in Z-index order

### Notes

- Verified on Illustrator 2025 and later

### Update History

- v1.0.17 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250806): Initial version
- v1.0.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.3 (20260928): The button row is now built with the shared part
- v1.0.4 (20260929): Dialog opacity changed to 98%
- v1.0.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.0.6 (20260930): "Original Stacking Order" no longer flips on every click: Ascending keeps the order, Descending reverses it, Random shuffles it. Fixed Cancel restoring the order reversed, and an error when running with no document open. Position sorting is now reliable. Revised labels and tooltips
- v1.0.7 (20260930): Cancel (including Esc and the close box) now puts every object back exactly where it was, including its position relative to unselected objects and its layer. Added keyboard shortcuts for the radio buttons (Z/X/Y, A/D/R). Dropped the script's own rightward shift on first open (the dialog still moves sideways to avoid the selection). Panel margins now follow the shared settings. Button rows with only right-side buttons are now centered
- v1.0.8 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.0.9 (2026-10-01): Updated the shared layout part to the latest version (no visible change)
- v1.0.10 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.0.11 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.12 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.13 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.0.14 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.15 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.16 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)

### Script info

- Version: v1.0.11
