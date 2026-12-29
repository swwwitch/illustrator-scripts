# Look up code for menu commands, tools and preferences

[![Direct](https://img.shields.io/badge/Direct%20Link-AiCommandPrefLookup.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/AiCommandPrefLookup.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiCommandPrefLookup.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Filter the list built into the script by kind, language, category and keyword, pick items, and get `app.executeMenuCommand()`, `app.selectTool()` or `app.preferences` get/set code. Use it as a reference for looking up IDs and keys from menu or setting names.

<img alt="A menu command selected (View > Hide/Show Edges)" src="../png/ss-1184-1578-144-20260927-161848.png" width="45%" />

### Features

- Kind: choose Menu commands, Preferences and/or Tools with checkboxes (multiple allowed)
  - Menu commands: `app.executeMenuCommand('…');`
  - Tools: `app.selectTool('…');`
  - Preferences: `app.preferences.get…Preference('…');` and `set…Preference('…', value);` in separate fields (Boolean / Integer / Real / String by type; the sample value comes from the actual preference file)
- Language: show menu and setting names in Japanese and/or English with checkboxes
- For Kind and Language, option-click (Alt-click) a checkbox to turn all on; option-click again to keep only the clicked one (the last checked one cannot be turned off)
- Category: filter by top-level menu (File, Edit, Object…) or preference section
- Keyword: filters names and IDs/keys as you type (case-insensitive, regular expressions allowed)
- With several items selected, the code is listed in list order (when preferences are mixed with other kinds, it goes into one field instead of separate get/set fields)
- Add names as comments: appends the name, such as `// File > New...`, to each line (off by default)
- Copy buttons: the button to the right of each code field copies that code to the clipboard (get and set can be copied separately for preferences)
- Memo: shows what a preference value means (such as the unit codes of `rulerType`) and caveats such as "takes effect after a restart"
- Recheck: finds items that need updating after an Illustrator upgrade (see below)

<img alt="get/set code and memo for the rulerType preference key" src="../png/ss-1184-1578-144-20260927-161920.png" width="45%" />

### How to use

1. Run the script (no document needs to be open)
2. Check the kinds and languages to show (several allowed), then filter by category or keyword
3. Select an item to see its name, code and memo
4. Copy the code with the copy button and paste it into your script

### Recheck

Recheck reads the settings folder of the running Illustrator (showing a progress bar while reading) and shows how it differs from the list.

- Compares with the keyboard shortcut files (.kys): lists menu commands and tools that may have been renamed or removed, and IDs missing from the list
- Compares with the preference files (Adobe Illustrator Cloud Prefs / Adobe Illustrator Prefs): lists keys missing from the list and type mismatches
- Opens the reference URLs in a browser (the Adobe Community thread, Ai Command Palette, sttk3's Notion database, Ten A's list)
- Opens the settings folder and saves the result as a text file (including the candidates as lines in the list format)

To update the source list, hand the saved text to Claude Code and ask it to check the candidates against the references, update the list and re-embed it.

When the Illustrator version the list was checked with differs from the running one, a notice appears at the top of the result.

<img alt="Recheck result" src="../png/ss-1304-1132-144-20260927-161952.png" width="50%" />

### Notes

- The list is built into the script. Its source is a text file combining the menu command list and the preference key list; embed it again after updating
- Trailing spaces are part of some IDs (e.g. `'Live PSAdapter_plugin_Ct  '`). Do not remove them from the output code
- A shortcut file is created when you save a set in Keyboard Shortcuts. Without one, Recheck cannot compare menu commands and tools
- Absence from the shortcut or preference files does not prove removal: commands outside the shortcut list and settings never changed are not written to those files
- The copy button creates a temporary text object, copies it and deletes it right away, because Illustrator scripts cannot send text to the clipboard directly. With no document open, it creates a temporary document and closes it

### Article

https://note.com/dtp_tranist/n/n0cf4826bf4a7

### Changelog

- v1.2.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.0 (20261001) : Folders now open in Path Finder while it is running, when the helper app OpenInFileViewer.app is installed
- v1.0.0 (20260927) : Initial release
- v1.0.1 (20260927) : Removed unnamed history preference keys (such as rulerType_1) from the list
- v1.0.2 (20260928) : The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.3 (20260928) : The button row is now built with the shared part
- v1.0.4 (20260929) : Dialog opacity changed to 98%
- v1.0.5 (20260930) : Fixed an error when running with characters selected by the Type tool
- v1.0.6 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.0.7 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.1 (2026-10-03) Fixed a typo in the Japanese menu command name for Show/Hide Rulers
- v1.1.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.0 (2026-10-09) Kind and Language are now checkboxes instead of radio buttons, so several can be shown at once. Option-click (Alt-click) turns all on; option-click again keeps only the clicked one
- v1.2.1 (2026-11-11) Updated the notes for Save/Export in Background (enableBackgroundSave / enableBackgroundExport): the value lives in Cloud Prefs and cannot be read with get. Added the English name row for the Objects on Path tool. Added Illustrator 31 menu commands (Window > Blend, Preferences > MCP and Tools) and preference keys (Enable MCP Server, show MCP and Tools status in the application header, and others)
- v1.2.2 (2026-11-22) Removed the version from the window title; the script name and version now show at the bottom left (click for About This Script)
- v1.2.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
