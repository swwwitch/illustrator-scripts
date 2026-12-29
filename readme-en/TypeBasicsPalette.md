# Set the basic text-composition attributes from a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-TypeBasicsPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/TypeBasicsPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TypeBasicsPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A docked palette that sets only the basic text-composition attributes (font size & leading,
auto kerning, proportional metrics, Tsume, and tracking) for the selected text. These five
features are extracted from UnifiedTypePalette.jsx and gathered into a single view.

### Script info

- Version: v1.2.6

### note

- [フォントサイズを変更しても行送りが変わらない問題｜DTP Transit 別館](https://note.com/dtp_tranist/n/n29e7115b5e70)
- 上位版：[統合文字組みパレット｜DTP Transit 別館](https://note.com/dtp_tranist/n/n4e2b79cf2891)

### Update History

- v1.2.6 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.2.5 (2026-12-15) Fixed the steppers and arrow keys applying a value counted from 0 (0.1 pt or 0%) when the field was blank, for example when the selected text has mixed values (a blank field is no longer stepped)
- v1.2.4 (2026-12-15) Fixed an earlier change sometimes not being applied when you made several changes while one was in progress (the latest value of each is now applied in order). When some text cannot be changed, the palette now says how many. Fixed Auto-calc for Leading sometimes computing from values read before the previous change was applied; its failures are now reported
- v1.2.3 (2026-12-15) Fixed the steppers and arrow keys sometimes applying a value computed from the previously selected text to newly selected text (nothing is applied; the values are reloaded and the footer says so)
- v1.2.2 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.2.1 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.0 (2026-11-20) The Auto-calc button for Leading (%) is now an icon (a magic wand)
- v1.1.6 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.5 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.4 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.1.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.2 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.1.1 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.0 (2026-09-27) Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.0.5 (2026-09-26) Renamed the file from `TypeBasicsPanel.jsx` to `TypeBasicsPalette.jsx`.
