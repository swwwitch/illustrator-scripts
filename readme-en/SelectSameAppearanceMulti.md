# Run "Select > Same > Appearance" from several reference objects at once

[![Direct](https://img.shields.io/badge/Direct%20Link-SelectSameAppearanceMulti.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/select/SelectSameAppearanceMulti.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SelectSameAppearanceMulti.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Runs Select > Same > Appearance once for each selected object and reselects everything the passes turn up. When a symbol instance is selected, it runs Same > Symbol Instance instead and selects only instances of the same symbol. The built-in commands accept only one reference object; this script processes several references in a single run.

### Features

- Uses every selected object, one at a time, as the reference for Same > Appearance
- For symbol instances, runs Same > Symbol Instance instead, selecting only instances of the same symbol (searched once per symbol, however many instances are selected)
- If a reference path has neither fill nor stroke, adds every path and compound path with neither fill nor stroke
- Combines the results of all passes and selects them together at the end
- No dialog — just select and run
- Japanese / English UI (alert messages only)

### Usage

1. Select the objects you want to use as references.
2. Run the script.
3. Every object matching any of the references (for symbol instances, every instance of the same symbol) is left selected.

For example, selecting one red-stroked object and one blue-filled object selects all red-stroked and all blue-filled objects at once. Adding an instance of symbol "A" also selects every instance of A.

### Notes

- If no document is open, or nothing is selected, the script shows an alert and exits.
- The reference objects themselves are included in the result.
- Matching is whatever Illustrator's Same > Appearance and Same > Symbol Instance consider a match; the script does not change that behavior.
- Only symbol instances selected directly are treated as symbols. A selected group is matched by its appearance, even if it contains symbols.
- Locked or hidden objects cannot be selected, so they never appear in the result.
- One menu command runs per reference object, so a large selection takes longer.
- The selection changes while the script runs. When it finishes, the result replaces the selection — the original selection is not restored.

### Article

[Select every object with the same color or attributes at once in Illustrator (Japanese)](https://note.com/dtp_tranist/n/n61c859d35d86)

### Update History

- v1.2.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.0 (20261001) : Symbol instances now select the instances of the same symbol
- v1.0.0 (20260906) : Initial release
- v1.1.1 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.2.0 (2026-10-21) Paths and compound paths with no fill or no stroke are also selected when a reference path has no fill or no stroke
- v1.2.1 (2026-11-12) Paths with no fill or no stroke are now added only when a reference path has neither fill nor stroke (fixes paths of other colors being selected when a reference had only its fill or only its stroke set to none). Faster: references already found by an earlier search are skipped, and less reselection is done. Runs in its own script engine (#targetengine) to start faster
- v1.2.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
