# Sort objects into layers by artboard

[![Direct](https://img.shields.io/badge/Direct%20Link-ArtboardLayerOrganizer.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/ArtboardLayerOrganizer.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ArtboardLayerOrganizer.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that distributes the objects in a document by artboard and organizes them into layers named "number_artboard name".
- Each object is assigned to an artboard by its centroid (for a clipping group, the centroid of its mask).
- Guides are collected on "_guide" (or sent to the artboard layers) and objects that belong to no artboard on "_pasteboard" (both created only when needed).
- Layer order is aligned with artboard order (1 -> 2 -> 3 ... from the top).

<img alt="The Organize Layers by Artboard dialog" src="../png/ss-678-1154-144-20260925-054219.png" width="40%" />

### Main Features

- Target Artboards
  - **Current artboard** / **All** (locked to "Current artboard" when the document has only one artboard)
- Layer Name Format
  - Toggle "Include number" and "Include name" (they cannot both be off)
  - Separator: Underscore (_) / Hyphen (-) / Space / None (default: underscore)
  - The separator applies only when both the number and the name are included
  - The resulting name is previewed live in the dialog, e.g. "Example: 1_Cover"
  - Falls back to "Artboard" when the artboard name is empty
- Guide Destination
  - **_guide layer** (default): collects every guide on _guide
  - **Each layer**: moves guides to the artboard layers like other objects, including those already on _guide
  - Ruler guides are judged by position (vertical position for horizontal guides, horizontal position for vertical ones) rather than by centroid, and move only when exactly one artboard spans that position. Guides spanning several artboards or none stay on _guide
  - With "Current artboard" and "_guide layer", the ruler guides that cross the current artboard are collected, including those that also cross other artboards
- Exclude options
  - Locked: Layers / Objects / Guides, Hidden: Layers / Objects / Guides (on by default except Guides)
  - Whatever you turn off is temporarily unlocked / shown for the move, then restored to its original state
  - "Layer names" accepts comma-separated layer names to leave untouched (default: bg)
  - Guides bypass the name-based exclusion and are still moved (locked / hidden ancestors and the Guides setting are respected)
- "After Organizing" toggle removes empty layers and sub-layers (on by default)
  - Sub-layers matching an exclusion rule are kept together with their contents
- Legacy layers (named after the artboard only) are merged into the new layers and removed (anything matching the Exclude options stays, and so does its layer)
- Target layers that are locked or hidden are temporarily unlocked / shown for the move, then restored
- "_guide" and "_pasteboard" are protected layers that are never deleted even when empty, including when they appear as sub-layers; _guide is brought to the front
- Reports the number of objects that could not be moved via an alert
- Automatic Japanese / English UI

### Workflow

1. Choose target artboards, layer name format, exclusions, and after-organizing options in the dialog
2. Collect the top-level objects and compute every centroid up front
3. Temporarily release the lock / hidden state of whatever is in scope, then move each object into the layer of the artboard containing its centroid
4. Send objects that belong to no artboard to _pasteboard / _guide and merge legacy artboard-named layers
5. Reorder the layers to match artboard order and restore the original lock / hidden state
6. Remove empty layers / sub-layers when requested

### Not Supported

- No open document (an alert is shown and the script exits)
- Locked or hidden layers and objects when the corresponding exclusions are on, plus any object under such an ancestor
- Layers listed under "Layer names" and their contents (guides excepted)
- Objects nested inside groups or symbols (only top-level objects are processed)
- The _pasteboard pass and legacy-layer merge are skipped in "Current artboard" mode
- Protected layers (_guide / _pasteboard) are never deleted, even when empty

### Update History

- v1.5.7 (2027-01-02) Fixed objects being merged into another artboard's layer when "Include name" was off and the artboard names were numbers. With "Current artboard", ruler guides are now collected on _guide by position rather than by centroid. Fixed objects and guides losing their own locked / hidden state when the destination layer was locked or hidden. Fixed hidden layers not being removed once empty. Added the missing space after the colon in the Japanese layer name example
- v1.5.6 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.5.5 (2026-12-21) Merging legacy layers now respects the Exclude options; before, locked and hidden objects and the contents of sub-layers listed under "Layer names" were moved as well. Clipping groups are now assigned by the bounds of their mask rather than by the full contents, including the parts clipped away
- v1.5.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.5.3 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.5.2 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.5.1 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.5.0 (2026-10-13) Added "Guide Destination" so guides can go to the artboard layers instead of _guide (ruler guides are judged by position)
- v1.4.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.4.5 (2026-10-01): The button row, previously always centered, is now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones. Unified the window and panel margins and spacing with the shared layout part
- v1.4.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.4.3 (2026-09-29): Dialog opacity changed to 98%
- v1.4.2 (2026-09-28): The button row is now built with the shared part
- v1.4.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.0 (2026-09-25): Added "Guides" to the Locked / Hidden exclusions. Fixed individually locked guides failing to move and being counted as failures (when off, they are unlocked for the move). Removed the separator checkbox; use "None" in the dropdown instead. Revised UI wording and tooltips
- v1.3.1 (2026-08-17): Fixed objects being counted as failures instead of moved when the Locked / Hidden exclusions were turned off. Fixed the script aborting while removing empty layers, and failures being counted twice. Excluded sub-layers are now kept together with their contents. Added the layer name preview, revised the UI wording, and cached centroid calculation for speed
- v1.3.0 (2026-05-26)
