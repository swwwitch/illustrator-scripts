# Fit overset text by adjusting size or area height

[![Direct](https://img.shields.io/badge/Direct%20Link-FitAreaText.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/FitAreaText.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FitAreaText.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that resolves overset text in selected area type / path text by adjusting the font size or the height of the area type.
- Besides simply removing the overset, it can also maximize the font size up to the largest size that still fits.
- When the selection contains area type, "Adjust Area Text Height" with "Auto size" is the default, so the frame height follows the text without touching the font size.
- In documents using variables / data sets, the original values are recorded in a tag and reset before each data set is processed.

<img alt="The Auto Fit Text Frame dialog" src="../png/ss-476-520-144-20260917-141948.png" width="50%" />

### Main Features

- **Shrink Text to Fit** (on by default): shrink the font size in 0.1 pt steps until the overset is gone
- **Maximize Text Size** (on by default): grow the font size (doubling) until it oversets, then shrink to fit — so the text fills the frame even when there was slack
- With both on, "Maximize" runs first, then "Shrink"
- **Adjust Area Text Height** (on by default when the selection contains area type): turning it on disables the font-size options and enables:
  - **Expand and fix**: toggle Auto Size on then off, expanding the frame just enough and fixing that height
  - **Auto size** (selected by default): apply Auto Size to the area type (expand only; never turned back off)
- When manual leading is set, the leading follows the font size at the same ratio
- Area type uses Illustrator's built-in `overflows` check when available; path text uses the character count on visible lines
- Text inside selected groups and text ranges (cursor selections) are also processed
- Tooltips on every option; automatic Japanese / English UI
- The default states (height mode, the option selected first, the font-size options) and the shrink step can be changed in the "User settings" block at the top of the script

### How to Use

1. Select area type or path type (a group, or a cursor selection inside the text, also works).
2. Run the script.
3. Choose what to run under "Adjustment Method" and click OK.

### Workflow

1. Alert and exit when nothing is selected; otherwise collect area type / path text recursively from the selection (de-duplicated)
2. On the first data set, record the original font size / height in a tag, and reset from it before each run
3. Apply the chosen adjustment (Maximize / Shrink / Expand and fix / Auto size) to the targets
4. Remove the tags after the last data set is processed

### Not Supported

- No open document, or nothing selected
- Point text (only area type and path text are targets)
- Locked, hidden, or non-editable text
- Text containing line breaks (the font-size processing alerts and aborts)
- Height adjustment and Auto Size do nothing when the selection contains no area type

### Article

https://note.com/dtp_tranist/n/n8c2e2568a6b7 (Japanese)

### Update History

- v2.3.14 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v2.3.13 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v2.3.12 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v2.3.11 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v2.3.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v2.3.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v2.3.8 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v2.3.7 (2026-10-01) The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v2.3.6 (2026-09-30) Fixed an error when running with characters selected by the Type tool
- v2.3.5 (2026-09-29) Dialog opacity changed to 98%
- v2.3.4 (2026-09-28) The button row is now built with the shared part
- v2.3.3 (2026-09-28) The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v2.3.2 (2026-09-17) Adjust Area Text Height with Auto size is now the default when the selection contains area type. Added tooltips to every option, moved the height options inside the panel (now "Adjustment Method"), revised the UI wording, and applied the house rules (user-settings / layout blocks, nested LABELS, JSDoc, shared helpers and dead-code removal)
- v2.3.1 (2026-03-04) Public release
