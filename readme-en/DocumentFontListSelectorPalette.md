# Pick from the text-composition combinations in use

[![Direct](https://img.shields.io/badge/Direct%20Link-DocumentFontListSelectorPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/DocumentFontListSelectorPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/DocumentFontListSelectorPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A docked palette that lists the text-composition combinations used in the
document (font, size, leading, Tsume, tracking, auto-kerning and proportional
metrics), deduped. Even for the same font, a different combination of these is
listed as a separate candidate.

The list is shown as eight columns: Count / Font / Size / Leading / Auto Kerning /
Tsume / Tracking / Prop. Metrics (proportional metrics shown as ON/OFF). Count is
the number of text frames that use the combination (a frame counts once).

- The palette is a centered row of top checkboxes ("Include locked text" /
  "Include hidden text" / "Current artboard only"), the column list, and
  a button area below it (left: an "Apply on click" checkbox / center: a spacer /
  right: "Refresh list" and "Select matching text" buttons)
- While "Apply on click" is ON, clicking a row applies that combination (font,
  size, leading, auto kerning, Tsume, tracking, proportional metrics) to the
  current selection; while OFF, clicking does not apply
- The "Select matching text" button selects the text frames containing
  characters that match the selected condition (this turns "Apply on click" OFF)
- The "Refresh list" button rescans the list on demand
- Turning on "Current artboard only" limits the scan and matching selection to
  text frames overlapping the active artboard (off = whole doc); the apply target
  is always the current selection
- While "Include hidden text" is OFF, hidden text (hidden items/groups, or items
  on hidden layers) is excluded from the scan and matching selection (ON includes it)
- While "Include locked text" is OFF, locked text (locked items/groups, or items
  on locked layers) is excluded from the scan and matching selection (ON includes it)
- The list is sorted by font, then size, leading, auto kerning, Tsume, tracking,
  and prop. metrics (not by count)
- The list is rescanned when shown, on "Refresh list", when a checkbox is toggled, and when you come back to the palette after switching to another document
- Matching selection leaves out locked or hidden text frames, because they cannot be selected
- Running the script while the palette is open brings that palette to the front
- Runs as a persistent palette (#targetengine). The persistent engine's app
  loses its DOM connection while the palette is shown, so all DOM work is
  delegated to the main engine via BridgeTalk (code wrapped in encodeURIComponent)

### Script info

- Version: v1.1.15

### Update History

- v1.1.15 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.14 (2026-12-15) Fixed the list order sometimes coming out wrong. Failures in applying, matching selection and loading the list are now reported. Locked or hidden text is left out of the selection. The list reloads after you switch to another document. Running the script again no longer opens another palette
- v1.1.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.10 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.1.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.8 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.1.7 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.1.6 (2026-09-26) Renamed the file from `DocumentFontListSelector.jsx` to `DocumentFontListSelectorPalette.jsx`.
- v1.1.5 (2026-09-25) The palette reference is now kept in the persistent engine so CloseAllPalettes.jsx can close it.
