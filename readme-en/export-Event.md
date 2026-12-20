# Export every artboard to PNG by naming rule

[![Direct](https://img.shields.io/badge/Direct%20Link-export--Event.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/export-Event.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/export-Event.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Exports every artboard to PNG, following per-name rules. It runs right away without opening a dialog.
When the export finishes, the output folder opens (macOS only).

### Settings

Change these under User settings in the script.

- `SHOW_DIALOG` (default `false`): set to `true` to choose the artboards in a dialog. The list shows each artboard's scale and background (transparent or white), and every artboard starts selected
- `CLOSE_AFTER_EXPORT` (default `false`): set to `true` to close the document after the export; if there are unsaved edits, you are asked whether to save
- `REVEAL_FOLDER` (default `true`): opens the output folder after the export (macOS only)

When the dialog is shown, `CLOSE_AFTER_EXPORT` and `REVEAL_FOLDER` set the initial state of its checkboxes.

### Export rules

- `title` / `title2` / `op` (including names with a `-...` suffix): exported at 100% on a transparent background
- `シンボル一覧` (Symbol List): excluded from the export
- Anything else: exported at 100% on a white background

Edit `buildExportJobs()` to add or change rules. Returning an empty array excludes the artboard; returning several entries exports it at several scales.

### Opening in Path Finder

With the helper app `/Applications/OpenInFileViewer.app` installed, the output folder opens in Path Finder when it is running, and in Finder otherwise. Without the helper app, it opens in Finder.

Build the helper app from [helpers/OpenInFileViewer.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/OpenInFileViewer.applescript) in this repository:

```
osacompile -o /Applications/OpenInFileViewer.app helpers/OpenInFileViewer.applescript
```

### Update History

- v1.3.0 (2026-12-21) Exports every artboard without opening the dialog (set `SHOW_DIALOG` to bring it back). `op` is now exported on a transparent background. Closing the document after export is now off by default. The output folder now opens only after the PNG files are written and the document has been closed
- v1.2.5 (2026-12-14) `Doorkeeper` is no longer exported at 200%; it is exported at 100% only
- v1.2.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.2.3 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.2.2 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.2.1 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.0 (2026-10-01) Added **Close the document after export** and **Open the output folder after export** below the list (both on by default; opening the folder is macOS only). With the helper app, the folder opens in Path Finder while it is running
- v1.1.2 (2026-10-01) Added space below the button row to match Illustrator's own dialogs
- v1.1.1 (2026-10-01) The progress palette's Cancel button now uses the shared button-row part. Unified the window and panel margins and spacing with the shared layout part
- v1.1.0 (2026-09-30) Choose the artboards to export in a dialog; the list shows the scale and background
- v1.0.5 (2026-09-27) Alerts and the progress window now switch between Japanese and English

### Script info

- Version: v1.3.0
