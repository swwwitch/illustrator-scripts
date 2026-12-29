# Build swatches and a gradient from the selection's colors

[![Direct](https://img.shields.io/badge/Direct%20Link-CreateGradientFromSelection.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/color/CreateGradientFromSelection.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CreateGradientFromSelection.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Extracts fill and stroke colors from the selection in layout order (left to right for horizontal rows, top to bottom for vertical stacks) and registers them in a swatch group.
- Builds a linear gradient from the extracted colors, optionally applying it to a new rectangle or saving it as a Graphic Style.
- When nothing is selected, two or more swatches selected in the Swatches panel can be used as the input instead.

### Main Features

- Recursively walks groups, compound paths, and text, collecting both fill and stroke colors (duplicates removed)
- **Make Global colors**: registers swatches as Global Process colors so they can be edited together later
- **Create gradient**: builds a linear gradient with the extracted colors assigned to its stops
  - **Smooth**: colors evenly spaced across the ramp
  - **Segmented**: hard-edged gradient (2 to 6 colors; disabled when 7 or more items are selected)
- **Create rectangle and apply gradient**: draws a rectangle filled with the new gradient
  - **Match selection size**: uses the bounding size of the selection (otherwise 100 pt square; fixed 200 x 100 pt when invoked from swatches)
  - Placed below and left-aligned for a horizontal selection, to the right and top-aligned for a vertical selection
- **Save as Graphic Style**: registers the rectangle's appearance as a Graphic Style (when rectangle output is off, a temporary rectangle on a temporary layer is used and removed afterwards)
- **Blend duplicates**: duplicates the selected objects and blends the duplicates, leaving the originals as they are (unavailable when colors come from swatches or only one object is selected)
- When the selection is detected as vertical, an action (gradient/90degree) rotates the gradient angle to 90 degrees
- Automatic Japanese / English UI, with tooltips on the key options
- Dialog values persist for the session inside the targetengine (cleared when Illustrator restarts)

### Workflow

1. Collect colors from the selected objects (or selected swatches) and detect the layout orientation
2. Set the color and rectangle options in the dialog
3. Create a new swatch group (AutoGradient) and register the extracted colors as AutoColor swatches
4. Build the gradient, then place the rectangle and register the Graphic Style as requested

### Not Supported

- No open document (exits silently)
- Fewer than two distinct colors found (exits silently)
- Empty selection combined with fewer than two selected swatches
- Objects with neither fill nor stroke, and objects whose bounds cannot be read
- No rectangle is created when every layer is locked or hidden

### Update History

- v1.10.11 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.9.2 (20260528): Current version
- v1.9.4 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.9.5 (20260928): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure
- v1.9.5 (20260928): The button row is now built with the shared part
- v1.9.5 (20260928): Clip groups are now measured by their mask (affects where the rectangle is placed)
- v1.10.0 (20260929): Merged CreateGradientFromSelection-Blend.jsx and added Blend duplicates (blends duplicates of the selected objects, leaving the originals as they are). Dialog opacity changed to 98%
- v1.10.1 (20260930): Merged CreateGradientFromSelection-Blend.jsx and added Blend duplicates (blends duplicates of the selected objects, leaving the originals as they are). Fixed an error when running with characters selected by the Type tool
- v1.10.2 (20260930): Button rows with only right-side buttons are now centered
- v1.10.3 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.10.4 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.10.5 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.10.6 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.10.7 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.10.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.10.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.10.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

