# Zoom and center the view on the selection

[![Direct](https://img.shields.io/badge/Direct%20Link-ZoomToSelection.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/ZoomToSelection.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ZoomToSelection.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Zooms and centers the active view on the selection.
- With several objects selected it fits their combined bounding box, leaving a little margin.
- With nothing selected it returns to 100% at the current position.
- The zoom is interpolated in small steps rather than jumping, giving an animated feel.

### Settings

- `ZOOM_FIT_RATIO`: margin factor when fitting (1.0 is exact, 0.9 leaves a 10% margin)
- `MAX_ANIMATION_STEP_COUNT`: upper bound on the number of interpolation steps
- `FRAME_DELAY_MS`: wait in milliseconds per frame

### Original idea

John Wundes - Zoom and Center to Selection v2.

http://www.wundes.com/js4ai/copyright.txt

The animation interpolation is based on ArtboardNavigatorPalette.jsx by Yuki Furushima.

### Update History

- v2.1.5 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v2.1.2 (2026-09-29) : Clip groups are now measured by their mask
- v2.1.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v2.1.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
