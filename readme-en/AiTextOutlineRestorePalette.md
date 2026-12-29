# Outline text and restore it later

[![Direct](https://img.shields.io/badge/Direct%20Link-AiTextOutlineRestorePalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/outline/AiTextOutlineRestorePalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiTextOutlineRestorePalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

## Overview

Sometimes, after text has been outlined for delivery, someone asks to fix just one character.

Once text is outlined, all that is left is a set of paths. Which font was it? What size, what leading? What about kerning? Reopening the original file would answer that, but the original file is not always at hand.

This script is a persistent palette that **writes the attributes into the object's note right before outlining, and reads that note later to turn the paths back into text**. As long as you have the outlined file, you can restore from it.

## Usage

### Outlining

1. Select the text.
2. Click **Outline with Note** in the palette.

The result is the same as a normal outline, except that the attributes are stored in the resulting object's note. What was saved is listed in the palette right away.

### Restoring

1. Select an outline (path or group) that carries a note.
2. Click **Restore Text**.

The note is parsed and the text frame is rebuilt.

The palette can also be closed with the `Esc` key.

## Restored properties

| Item | Notes |
| --- | --- |
| Text | Multi-line supported |
| Type | Point type / area type / type on a path |
| Width / height | Size of the area type frame (pt); restored with a frame of the same size |
| Thread | Position in a thread of linked area type; frames of the same thread are relinked on restore |
| Format runs | Ranges whose format differs from the first character (font, size, leading, tracking, scale, fill color, baseline shift, tsume); the list shows the count |
| Per-paragraph alignment | Paragraphs whose alignment differs from the first paragraph; the list shows the count |
| Path of type on a path | The path is kept as a guide and the type is put back on it on restore; not shown in the list |
| Orientation | Vertical / horizontal |
| Font | Saved as the PostScript name |
| Font size | |
| Leading | |
| Auto leading | When on, the leading value is not written and leading returns to automatic |
| Horizontal / vertical scale | |
| Kerning | Metrics / Optical / Metrics (Roman Only) / None |
| Proportional metrics | Follows the kerning method |
| Tracking | |
| Tsume | |
| Alignment | Left / center / right / justify (including how the last line is handled) |
| Kinsoku | Saved as the set name |
| Mojikumi | Saved as the set name |
| Fill color | CMYK / RGB / Gray / Spot (with tint) |
| Coordinates | Based on geometricBounds; not shown in the list |

## What cannot be restored

This is the part that is easy to misread, so here is a summary.

**Only the main attributes come back per character.** Font, size, leading, tracking, scale, fill color, baseline shift and tsume, plus per-paragraph alignment, are restored even when they vary by character or paragraph. Kerning method, kinsoku and mojikumi are restored from the first character or paragraph for the whole text. Paragraph and character styles are not restored.

**Type on a path keeps its path as a guide.** Before outlining, a guide with the same shape is created (named "パス上文字のガイド …"); on restore the guide is turned back into a path and the type is put back on it. If the guide was deleted or locked, the text is restored as point type.

**Gradient and pattern fills are not supported.** They are saved as empty and the restored text keeps the default color (this is deliberate, so the text never becomes invisible).

**A kinsoku setting of "none" is skipped on restore.** Illustrator does not allow assigning "none" to kinsoku from a script. Paragraphs that had no kinsoku keep the default kinsoku after restore. Mojikumi, on the other hand, can be restored as "none".

**Missing fonts are named in the status line.** If the names do not fit, hover over the status line to see the full list. Fonts that Illustrator still knows by name (missing fonts) are kept under that name; others fall back to the default font. Either way, the other attributes are still restored; the process does not stop.

**Japanese-only attributes are not handled in English locales.** Orientation, kinsoku, mojikumi and tsume are neither saved, displayed nor restored.

**Area type frames are restored as rectangles.** Even for a circle or polygon frame, only the width and height are saved. The frame's fill and stroke, columns and inset spacing are not restored.

**Selecting one frame of linked area type outlines the whole thread.** Each frame's note stores the text of the whole story; on restore the frames are relinked and the text flows through them. If only some frames are selected for restore, only those are linked. A thread with a locked or hidden frame is not outlined, so the thread is never half unlinked.

**Older notes skip only the items they do not record.** Outlines created by earlier versions can still be restored, as far as their notes go.

## Restore options

| Option | On (default) | Off |
| --- | --- | --- |
| Keep outline data | The original outlines are moved to the `outlined_text` layer | The outlines are deleted after restore and no `outlined_text` layer is created |
| Restore text to a separate layer | Text is restored to the `restored_text` layer | Text is restored to the same layer as the outline and no `restored_text` layer is created |

The stashed outlines are set to 30% opacity and locked. The layer itself is sent to the back, given the template-layer attribute, and locked, so it does not get in the way of the restored text. They are placed directly on the `outlined_text` layer, not wrapped in a group of their own.

The `outlined_text` layer is not created again and again: an existing one is unlocked and reused, so all outlines are collected on a single layer.

### Before handing off files

The notes on outlined objects still contain the original text and font names. If you restore with **Keep outline data** on, the `outlined_text` layer (a template layer, so it does not print) also stays in the file. Some recipients may care about this; if so, clear the notes in the Attributes panel or delete the `outlined_text` layer before handing off the file.

Once the restore finishes, the active layer is set back to the restore target (`restored_text`, or the layer the text actually landed on when Restore text to a separate layer is off).

## The two buttons

- **Load Note**: loads the selected object's note and shows it in the list
- **Attributes**: toggles Illustrator's Attributes panel (for viewing or editing the note directly)

The selected object's note is also loaded automatically when the palette opens. With several objects selected, the **first object that carries a note** is shown.

## Targets

- Outlining: TextFrame (including text inside selected groups, except text used as a mask inside a group)
- Restoring: PathItem and GroupItem carrying a note (including those inside selected groups)

## Notes

Notes are saved with Japanese labels for compatibility. In English locales, item names and enumerated values are converted to English just before display. Numbers, font names and color values pass through unchanged.

The internal name of a mojikumi set varies between environments (spacing, separators, case), so names are normalized before being compared. When that still fails, a fallback resolves the internal romanized name by prefix match.

Because a persistent palette in Illustrator loses its connection to the DOM while it is displayed, all object manipulation is delegated to the main engine via BridgeTalk. When there is no response after 60 seconds, the status reads "Waiting for a response" and no other operation is accepted until the result arrives (up to 2 minutes). The result is shown in the status when it arrives.

The template-layer attribute cannot be set through the API, so a temporary action is loaded and played instead. The action is unloaded when the palette is closed. If the action renames other layers to `outlined_text`, their names are given back.

## Article

[Restoring outlined text in Illustrator (Japanese)](https://note.com/dtp_tranist/n/nc476be8ad43c)

## Update history

- v2.3.7 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v2.3.6 (2026-12-15) When outlining or restoring gets no response after 60 seconds, the status now reads "Waiting for a response" instead of "Error", and no other operation is accepted until the result arrives (pressing again no longer runs it twice). If the template-layer action renames other layers to `outlined_text`, their names are now given back
- v2.3.5 (2026-12-15) A thread of linked area type with a locked or hidden frame is no longer outlined (the thread came half unlinked). When restoring a thread fails partway, the empty frames made so far are no longer left behind. Fixed an error when text is selected with the Type tool. Fixed a typo in the temporary action definition and how existing `outlined_text` layer names are matched
- v2.3.4 (2026-12-15) Fixed restore deleting sublayers with their contents when it merged existing `outlined_text` layers into one (sublayers are now moved too, and only layers left empty are removed)
- v2.3.3 (2026-12-15) The cleanup on close (unloading the temporary action) is now sent without waiting for a reply; closing could hang or crash Illustrator
- v2.3.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v2.3.0 (2026-11-24) Formats that vary by character or paragraph (font, size, leading, tracking, scale, fill color, baseline shift, tsume, alignment) are saved and restored. Type on a path keeps its path as a guide and is put back on it on restore. Missing fonts are named in the status line (including fonts kept as missing fonts)
- v2.2.0 (2026-11-24) Linked area type is supported. Text and noted outlines inside groups can now be processed by selecting the group (groups left empty are removed). The restore redraws only once, so it runs faster. Vertical text is now created vertical from the start (changing the orientation partway through the restore could leave the fill color, alignment and other attributes unapplied). Spot color tints are saved and restored. No invisible rectangle is left behind when area type cannot be created
- v2.1.0 (2026-11-24) Area type is supported: the type and the frame's width and height are saved in the note and restored as area type of the same size
- v2.0.13 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v2.0.11 (2026-10-16) Custom mojikumi sets defined in the document are now saved and restored
- v2.0.10 (2026-10-10) Fixed the palette operating on another Illustrator version when several versions are running
- v2.0.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v2.0.8 (2026-10-03) Moved to the shared persistent engine `SwwwitchPalettes` so CloseAllPalettes can close it
- v2.0.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v2.0.6 (2026-09-28): Temporary action files now go to Folder.temp, and the action set and temporary file are cleaned up even on failure; in Japanese, the error text now uses a full-width colon; temporary actions on the BridgeTalk side now use the shared part
- v2.0.4 (2026-09-02): Fixed a missing redraw after restore when Keep outline data is off, which left the deleted outlines visible on screen. The active layer is now always set back to the restore target (a locked `outlined_text` layer could stay selected when Restore text to a separate layer was off). Stashed outlines are no longer wrapped in a group of their own. The list display order is now driven by the note field table. Japanese-only attributes are no longer read at all in English locales. The busy flag is reset in a `finally` block
- v2.0.1 (2026-07-31): Moved the overview into the README, tidied the basic info block, updated the article URL
- v2.0.0 (2026-07-05): Japanese labels for kinsoku and mojikumi in the listbox, reordered display, `outlined_text` layer reuse, new title, localized listbox item names and values, split Outline and Restore Text panels, added the Keep outline data and Restore text to a separate layer options, helpTips on panels and listbox, unified note wording, and Japanese-only attributes skipped in English locales
- v1.10 (2026-07-05): Added saving and restoring of alignment, the auto-leading flag, horizontal/vertical scale, kinsoku and mojikumi
- v1.9 (2026-07-04): Persistent palette, text restore, note display, kerning and fill color restore, multi-line support, robustness
- v1.0 (2024-07-23): Initial version
