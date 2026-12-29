# Export every artboard to PNG by naming rule

[![Direct](https://img.shields.io/badge/Direct%20Link-export--Event.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/export-Event.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/export-Event.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Exports every artboard to PNG, following per-name rules.
When the export finishes, the output folder opens (macOS only).

The dialog opens only on the first run, where you can choose the artboards to export and change the options with **Settings...**. From the second run on, the script runs right away without it.

### Opening the dialog

To open the dialog again, do either of the following.

- Hold Option while running the script
- Turn on **Open the dialog on every run** in **Settings...**

The list shows each artboard's scale and background, and every artboard starts selected. The dialog also opens when there is nothing to export, so you can fix the rules.

### Settings

Change these with **Settings...** in the dialog. They are saved and kept after Illustrator restarts. **Reset to Defaults** restores the original values.

- Export rules: scale (1 to 776%) and background (transparent, white, or don't export) for each artboard name. Rules can be added and deleted
- Subfolder: leave it empty to save in the document's folder, or enter a name to create a folder with that name and save there
- Start file names with the document name (on by default)
- Anti-aliasing (on by default)
- Close the document after export (off by default): if there are unsaved edits, you are asked whether to save
- Open the output folder after export (on by default, macOS only)
- Open the dialog on every run (off by default)

### Export rules (defaults)

- `title` / `title2` / `op`: exported at 100% on a transparent background
- `シンボル一覧` (Symbol List): not exported
- Other artboards: exported at 100% on a white background

A rule applies to artboards with the same name and to names with a `-...` suffix, such as `title-1`. When several rules match, the one with the longest name is used.

### Opening in Path Finder

With the helper app `/Applications/OpenInFileViewer.app` installed, the output folder opens in Path Finder when it is running, and in Finder otherwise. Without the helper app, it opens in Finder.

Build the helper app from [helpers/OpenInFileViewer.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/OpenInFileViewer.applescript) in this repository:

```
osacompile -o /Applications/OpenInFileViewer.app helpers/OpenInFileViewer.applescript
```

### Update History

- v1.4.1 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.0 (2026-12-21) Added **Settings...** to the dialog. You can change and save the export rules (scale, background, or don't export for each artboard name), subfolder, file names, anti-aliasing, what happens after the export, and whether the dialog opens on every run. The dialog opens on the first run and when you hold Option while running the script. `シンボル一覧-...` is no longer exported either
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

- Version: v1.4.1
