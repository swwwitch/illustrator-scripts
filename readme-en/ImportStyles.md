# Import styles from an AI file into a destination

[![Direct](https://img.shields.io/badge/Direct%20Link-ImportStyles.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/style/ImportStyles.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ImportStyles.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Picks a pre-registered AI file from a list and imports its contents into the current document.
- Graphic styles, brushes, symbols, and font samples come along with the pasted objects.
- The candidate list is persisted in a TSV file (`ImportStyles_candidates.tsv`) and can be extended from the dialog.

### Folder Setting

- The folder that holds your style AI files is chosen with a folder dialog on first launch (it is empty until then).
- The chosen folder is stored in `Folder.userData/illustrator-scripts/ImportStyles.json` and reused on every later run.
- The **Folder…** button in the dialog lets you change it at any time (switching reloads the candidates TSV of that folder).

### Main Features

- Candidates are shown in a headered, scrollable 2-column ListBox (Content / Filename)
- **Category** radio buttons (**All**, **Style/Brush/Symbol**, **Fonts**) filter the list (**All** by default)
- Search field plus a **Search** button filters both content name and filename, case-insensitively (applied only on button click)
- Confirm with a double-click, the Enter key, or the **Load** button
- Cmd+F (Ctrl+F on Windows) focuses the search field; Enter inside the field runs the search
- **Add** button: choose any AI file, copy it into the styles folder, then register or overwrite it in the candidates TSV with a display name and a category (auto-detected from the filename)
- **Paste into** radio buttons (**Current layer** or **Dedicated layer (// _imported)**) choose the destination (**Current layer** by default). The dedicated layer is created if missing, then unlocked and made visible
- The candidates TSV has three columns, `label / path / category`; the legacy check column (0|1) is ignored on load
- When no TSV exists, every `*.ai` in the configured folder is listed automatically (the category is guessed from the file name)
- Automatic Japanese / English UI

### Workflow

1. Choose an AI file and a destination in the dialog
2. Open it and copy every object inside the working artboard
3. Close the AI file without saving
4. Return to the original document, prepare the destination layer, and paste

### Not Supported

- No destination document open (alerts and exits right at launch)
- A candidate path that no longer exists (shows an alert and exits)
- An AI file with nothing on its active artboard (alerts and exits, so stale clipboard contents are never pasted)
- Objects outside the working artboard are not copied
- Due to Illustrator's behavior, at least one Graphic Style / Brush always remains

### Update History

- v1.5.17 (2027-01-02): Fixed the script name and version at the bottom left of the window, and "DTP Transit" at the bottom right, not being shown
- v1.5.16 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (2025-08-14): Initial release
- v1.1 (2025-08-15): Added delete option in CANDIDATES to remember after loading
- v1.2 (2025-08-15): Load CANDIDATES from an external TSV file
- v1.3 (2025-08-15): Added Category column (Style/Brush/Symbol/Font) and a category dropdown on Add
- v1.4 (2025-08-15): Switched to a standard 2-column ListBox, removed the delete option, added category radios and a Search button, unified the destination layer to "// _imported", refreshed docs
- v1.5.0 (2026-07-01): Structured localization (nested LABELS + dotted L()), wrapped everything in an IIFE, added shared panel setup (setupPanel), tidied variable/function names, split the add flow into functions, reduced duplication and unnecessary try blocks
- v1.5.1 (2026-08-02): Moved the styles folder from a hard-coded path to a stored preference (picked on first launch, changeable with [Folder…]), added Paste into radios (current layer / dedicated layer, current layer by default), added an All category, Cmd+F focuses the search field, blocked pasting stale clipboard contents when the artboard is empty, moved the open-document check to launch time, listed the folder's AI files when no TSV exists, and stopped early when the current layer is locked or hidden
- v1.5.3 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.5.4 (2026-09-28): The button row is now built with the shared part. Settings are now saved through the shared part (stored in Folder.userData/illustrator-scripts/ImportStyles.json). Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held)
- v1.5.5 (2026-09-29): Dialog opacity changed to 98%
- v1.5.6 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.5.7 (2026-09-30): Dropped the script's own rightward shift of the dialog on first open
- v1.5.8 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.5.9 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.5.10 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.5.11 (2026-10-29): Fixed closing an already-open library file without saving its changes (the import stops when the file is the destination itself). [Add] now asks before replacing a same-named file and copies nothing when the name dialog is cancelled. The selection is cleared before pasting so selected text is not replaced. [Add] also clears the search query so the new item shows in the list
- v1.5.12 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.5.13 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.5.14 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.5.15 (2026-12-27) Fixed the letter-key shortcuts not working in the dialog (shared part updated)

