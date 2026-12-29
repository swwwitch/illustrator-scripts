# Replace the selected text with its font information

[![Direct](https://img.shields.io/badge/Direct%20Link-ConvertFontInfo.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/ConvertFontInfo.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ConvertFontInfo.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that converts selected text into font information.
- Choose a conversion format in the dialog and rewrite the target text with an immediate preview.
- The right column shows conversion results generated from the actual font information of the selected text.
- Reapplies the selected format on OK, and restores original contents, font, size, and justification when canceled.

### Main Features

- Choose from font family, style, font family + style, PostScript name, full name + size, or detail view
- Defaults to Font Family + Style
- Switch conversion formats with the F/S/B/P/M/D keys
- Confirm with the Enter / Return key (OK is the default button)
- Detail view separates label lines and value lines, and sets justification to left
- Keeps references to the selected text frames, so the same targets are updated even if the selection changes during preview
- Converts font size according to the Illustrator "Type Units" preference and rounds it to two decimals
- Japanese and English UI support

### Update History

- v1.1.18 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250509): Initial version
- v1.1.0 (20260428): Expanded conversion formats and added actual font preview, keyboard shortcuts, and final reapply on OK
- v1.1.1 (20260608): Allow running from a partial character selection (TextRange), made OK the default button, internal refactor
- v1.1.2 (20260611): Removed the redundant re-apply on OK to avoid crashes (commit the previewed state as-is)
- v1.1.4 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.1.5 (20260928): Fixed px font sizes being scaled as 96 dpi (1 px equals 1 pt in Illustrator). Feet, meters and yards are now converted too; inches shown as "in". The button row is now built with the shared part
- v1.1.5 (20260928): Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.1.6 (20260929): Dialog opacity changed to 98%
- v1.1.7 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.1.8 (20260930): Button rows with only right-side buttons are now centered
- v1.1.9 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.1.10 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.1.11 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.1.12 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.13 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.1.14 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.15 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.16 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.17 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)

### Script info

- Version: v1.1.13
