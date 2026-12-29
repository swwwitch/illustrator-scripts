# Center vertically while keeping horizontal positions


[![Direct](https://img.shields.io/badge/Direct%20Link-VerticalCenterAlignAsGroup.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/single-function/VerticalCenterAlignAsGroup.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/VerticalCenterAlignAsGroup.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---


### Overview

Temporarily groups the selected objects, then runs Align Vertical Centers from the Align panel. The horizontal position is left untouched, so only the vertical placement changes.

Align panel commands cannot be called from the DOM, so the script writes an action definition to a temporary file, loads it, runs it, and discards it right away — the "dynamic action" approach.

### Features

- Centers vertically only; no horizontal alignment is applied
- Groups the objects temporarily when two or more are selected, and ungroups them afterwards
- Turns on Align to Glyph Bounds (point type and area type) for the run only, then restores the previous state
- Promotes a text selection made with the Type tool to the text object itself
- Stops with an alert when the selection spans multiple layers
- Always removes the loaded action, so nothing is left behind in the Actions panel

### How it works

1. Check that a document is open and something is selected
2. If characters are selected, reselect the text object instead
3. Check that the selection does not span multiple layers
4. Save the current Align to Glyph Bounds state and turn it on
5. Group (when more than one object is selected) → center vertically with the action → ungroup
6. Restore Align to Glyph Bounds

### Notes

- The alignment reference (selection / key object / artboard) follows the Align panel setting. **With "Align to Selection", grouping leaves a single object, so nothing moves.** Set the reference to the artboard or a key object before running the script.
- Multi-layer selections are rejected because grouping moves every object to the layer of the frontmost one, and ungrouping does not send them back.
- Grouping and ungrouping add two extra undo steps.
- Running it on a character selection inside threaded text targets every text object of that story.
- To center horizontally as well, use [CenterAlignAsGroup](CenterAlignAsGroup.md).

### Update history

- v1.0.6 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.3 (20260928) : Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure
- v1.0.3 (20260928) : Clip groups are measured by their masks when finding the artboard the selection is on
- v1.0.0 (20260821) : Initial release
- v1.0.4 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.5 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
