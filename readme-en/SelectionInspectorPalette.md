# Inspect text, anchor and missing-link counts

[![Direct](https://img.shields.io/badge/Direct%20Link-SelectionInspectorPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/SelectionInspectorPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SelectionInspectorPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

## Overview

"How many text frames are in this document?" "How many anchor points?" "Are there any broken links left?" — the numbers you want before handing off a job, or when sizing up how much work is left, aren't all in Illustrator's panels. The Document Info panel has some of them, but never side by side with the current selection.

This script is a **persistent palette that shows the selection and the whole document next to each other**. Keep it open, change the selection, press Refresh, and the numbers update. Object notes (the Attributes panel note field) can be read and edited from the same palette.

## Usage

1. Run the script (the palette appears)
2. Select the objects you want to count
3. Press Refresh (Cmd+R)

With nothing selected, only the document totals are counted. The palette stays open, so changing the selection and pressing Refresh is all it takes to get new numbers.

Running the script again while the palette is open closes the existing one first, so you never end up with duplicates.

## What is counted

Every value is formatted as **"Selection / All"** (Artboards shows the document total only).

The palette has two columns.

### Left column

| Panel | Rows |
| --- | --- |
| Basics | Artboards (total only), Objects |
| Text Frames | Text frames, point type, area type, path text |
| Characters & Paragraphs | Characters, paragraphs, line breaks |
| Images | Linked, embedded, broken links |
| Notes | The selected object's note (read-only) |

### Right column

| Panel | Rows |
| --- | --- |
| Groups | Groups, top-level groups, clipping groups |
| Transparency | Opacity < 100, blend mode != Normal |
| Paths | Paths, open paths, closed paths, anchor points, handles, compound paths, compound shapes |
| Guides | Ruler guides, artboard guides, other guides |

A status line at the bottom reports the result ("Selected 3 object(s)") or any error.

## Counting rules

A few rules are worth knowing.

- **Object count (All)** includes the contents of groups and compound paths.
- **Selection stats** are counted recursively inside groups, so selecting a single group still counts the text, paths, images, groups and so on within it.
- **Top-level groups** are groups that are not inside another group. Nested groups are not counted; clipping groups are included.
- **Guides** (paths with `guides=true`) are excluded from the path stats; they are counted separately in the Guides panel.
- **Line breaks** is the number of newline characters in the text contents.
- **Handles** counts direction lines that sit away from their anchor point (up to two per anchor).
- **Embedded** counts the images embedded in the document, including artwork rasterized in Illustrator.
- **Broken links** are linked images whose file is missing. They are also included in the linked count.
- **Compound shapes** are detected as `PluginItem`s whose name contains "Compound Shape".

### How guides are classified

Guides are split into three kinds by their shape and the artboard sizes. Only horizontal or vertical two-point paths can be classified.

| Kind | Test |
| --- | --- |
| Ruler guide | Longer than the largest artboard edge in the document |
| Artboard guide | Matches the width or height of some artboard (0.5pt tolerance) |
| Other guide | Neither of the above |

Guides made from shapes, and anything else that isn't a two-point path, fall into "Other guides".

## Editing notes

The Notes tab edits the note (Attributes panel note field) of each selected object.

- One field per selected object; scroll to see more than 10.
- Fields are ordered by position: top to bottom, then left to right at the same height.
- Apply writes the note to that object and recounts automatically.

The Notes panel on the Info tab shows the note itself when there is exactly one, and "Multiple notes found" when there are several.

If the document or selection changed after the notes were loaded, Apply writes nothing. It reloads the notes for the current selection and reports "The selection changed, so the notes were reloaded. Nothing was applied."

## Export

Export saves the stats as a plain text file on the desktop.

- File name: `count-<document>-YYYYMMDD.txt` (`-2`, `-3` and so on are added when the name is taken)
- Contents: the same rows as the palette, grouped into sections, plus any non-empty notes.

## Keyboard shortcuts

| Key | Action |
| --- | --- |
| Cmd+R | Refresh (recount) |
| Opt+I | Info tab |
| Opt+M | Notes tab |
| Esc | Close |

Enter is deliberately unassigned, because it conflicts with editing notes.

## Notes

- Because the palette runs in its own engine (`#targetengine`), it cannot touch the document directly. Counting and note writing are delegated to the main engine via BridgeTalk.
- Selection changes are not detected automatically — press Refresh (Cmd+R).
- With no document open, the status line says so and every value shows "-".
- If Illustrator doesn't answer within 300 seconds, the status line reports "No response from Illustrator".
- The palette position is kept for the current Illustrator session only and resets on restart.

## Article

[Illustrator: a script for inspecting the current selection (Japanese)](https://note.com/dtp_tranist/n/nefcb1ce828ce)

## Changelog

- v1.8.1 (2027-01-02) Fixed the script name and version at the bottom left of the window, and "DTP Transit" at the bottom right, not being shown
- v1.8.0 (2027-01-02) Added Top-Level Groups to the Groups panel (nested groups are not counted). Fixed the window growing very tall when many objects were selected (the Notes tab shows 10 fields at a time and scrolls; the 100-field limit is gone). Fixed the embedded image count always being 0. Fixed long numbers and some English labels being cut off. Exported files are now always UTF-8
- v1.7.17 (2026-12-30) Fixed the forced line break count always being 0
- v1.7.16 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.15 (2026-12-15) Selecting a group now also counts the links, embedded images, transparency, groups and so on inside it (before, only paths and text). Fixed an error when counting while editing text (it now counts the whole document as with no selection). Export no longer overwrites a file with the same name; it adds a serial number. The Notes tab now shows up to the first 100 fields (selecting thousands of objects froze the palette)
- v1.7.14 (2026-12-15) Fixed Apply on the Notes tab writing the note to a different object when the selection changed after the notes were loaded (it now writes nothing, reloads the notes and says so)
- v1.7.13 (2026-12-15) Closing no longer redraws the document, which could crash Illustrator
- v1.7.12 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.11 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.10 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.9 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v1.7.8 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.7.7 (2026-10-04) Faster counting in documents with many paths. Fixed the whole-document totals counting the contents of groups and compound paths more than once. Shows a progress bar when counting takes a while
- v1.7.6 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v1.7.5 (2026-10-01) Unified the window and panel margins and spacing with the shared layout part
- v1.7.4 (2026-09-28) Keyboard shortcuts now use the shared part (ignored while Cmd etc. are held).
- v1.7.4 (2026-09-28) In Japanese, the status-line error text now uses a full-width colon.
- v1.7.3 (2026-09-26) Renamed the file from `SelectionInspector.jsx` to `SelectionInspectorPalette.jsx`.
- v1.7.1 (2026-07-31): Added the basic info block and trimmed the header overview down to a README pointer
- v1.7.0 (2026-07-02): Palette conversion (`#targetengine` + BridgeTalk delegation), refresh button and status line, localization reorganized into categories with `L()`
- v1.6.1 (2026-03-16): Localization cleanup (export strings and section headings moved into `LABELS`)
- v1.6 (2026-03-16): Added the Notes panel below Images
- v1.5.3 (2026-03-14): Remember and restore the dialog position during the session
- v1.5.2 (2026-03-12): Recursively count text stats inside groups
- v1.5.1 (2026-03-12): Recursively count path stats inside groups
- v1.5 (2026-03-02): Added the guide breakdown, excluded guides from path stats, updated the layout and export
- v1.4.1 (2026-03-02): UI tweaks (OK to Close, removed Cancel, moved Export to the left)
- v1.4 (2026-03-01): Added the forced line break (soft return) count
- v1.3 (2026-03-01): Added the handle count for paths
- v1.2 (2025-08-07): UI adjustments
- v1.1 (2025-08-06): Added the export feature
- v1.0 (2025-08-06): Initial version
