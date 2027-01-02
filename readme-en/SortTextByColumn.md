# Sort tab-delimited text by a chosen column

[![Direct](https://img.shields.io/badge/Direct%20Link-SortTextByColumn.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/sort/SortTextByColumn.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SortTextByColumn.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that sorts tab-delimited text in a text frame based on a specified column.
- Supports numeric, string, ascending, descending, and random sorting, and can automatically detect header rows.

### Main Features

- Column-specific sorting for tab-delimited text
- Auto-detect numeric columns, supports comma-separated numbers
- Ascending, descending, and random sort orders
- Auto-detect header row presence
- Japanese and English UI support

### Process Flow

1. Select a text frame
2. Configure sort column, order, and header settings in dialog
3. Sort text lines by specified column
4. Optionally split header and body and reconstruct

### Article

[DTP Transit 別館 (Japanese)](https://note.com/dtp_tranist/n/ncc89f822d2d2)

### Update History

- v1.0.21 (2027-01-02): The dialog now shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.0.20 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250615): Initial version
- v1.0.1 (20250617): Added header option
- v1.0.2 (20250617): Supported comma-separated numbers
- v1.0.3 (20250617): Added random sort function
- v1.0.4 (20250617): Auto-select numeric column
- v1.0.5 (20250617): Auto-detect header row
- v1.0.6 (20250617): Allow incomplete tabs in header
- v1.0.8 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.9 (20260928): The button row is now built with the shared part
- v1.0.10 (20260929): Dialog opacity changed to 98%
- v1.0.11 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.0.12 (20260930): Button rows with only right-side buttons are now centered
- v1.0.13 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.0.14 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.0.15 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.0.16 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.17 (2026-10-07): Fixed broken ordering for cells with commas (e.g. "Tokyo, Japan"), errors on rows with missing columns or empty text, and the header disappearing when the text starts with a blank line. Rows with an empty cell now stay at the end in both orders, and sorting was reworked so descending order and equal values stay stable. Column previews are truncated to 10 characters; the English column label and messages were corrected. Reworded the panel, checkbox and tooltip labels, and cleaned up the code
- v1.0.18 (2026-10-16): Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.19 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
