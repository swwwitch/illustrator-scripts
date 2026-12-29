# Replace the selection with a symbol chosen from the document

[![Direct](https://img.shields.io/badge/Direct%20Link-%E3%82%B7%E3%83%B3%E3%83%9C%E3%83%AB%E3%81%AB%E7%BD%AE%E3%81%8D%E6%8F%9B%E3%81%88--sw.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/symbol/%E3%82%B7%E3%83%B3%E3%83%9C%E3%83%AB%E3%81%AB%E7%BD%AE%E3%81%8D%E6%8F%9B%E3%81%88-sw.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/%E3%82%B7%E3%83%B3%E3%83%9C%E3%83%AB%E3%81%AB%E7%BD%AE%E3%81%8D%E6%8F%9B%E3%81%88-sw.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Picks a symbol from the ones registered in the document and replaces the selected objects with instances of it.

### Usage

1. Select the objects you want to replace.
2. Run the script.
3. Choose a symbol from the list and click OK.

### Notes

- The list shows a limited number of symbols at a time; scroll to reach the rest.
- Large selections can take a while to process.
- Based on "シンボルに置き換え.jsx" by Toshiyuki Takahashi ([graphicartsunit.com](http://www.graphicartsunit.com/)).

### Update History

- v0.6.6 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v0.5.0
- v0.5.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v0.5.2 (2026-09-28): Removed the trailing space after the colon in English field labels ("Symbol: " -> "Symbol:"). The button row is now built with the shared part. Fixed the dialog failing to open because it was shown before LABELS were set, and the title showing version 0.5.0
- v0.5.3 (2026-09-29): Dialog opacity changed to 98%
- v0.5.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v0.5.5 (2026-10-01) The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v0.5.6 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v0.6.0 (2026-10-01) The dialog now has two columns, with a reference point (9-axis) picker on the right. The symbol is aligned with the original object at that point (previously always centered). Added English UI (title and messages). The script now explains and stops when no document is open or the document has no symbols, and reports "no objects selected" when characters are selected with the Type tool
- v0.6.1 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v0.6.2 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v0.6.3 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v0.6.4 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v0.6.5 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

