# Export the active artboard as PNG24

[![Direct](https://img.shields.io/badge/Direct%20Link-export200.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/export200.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/export200.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Exports the active artboard as PNG24.
- 200% resolution, clipped to the artboard, with anti-aliasing
- The background is fixed to white (no transparency)
- Saved next to the document as `<document name>.png`
- The "Guides Preview for Trim View" layer is hidden during the export and shown again afterwards
- On macOS the destination folder is revealed in Finder when the export finishes

### Usage

1. Make the artboard you want to export active
2. Run the script

### Update History

- v1.1.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.1 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.0 (2026-10-01) Folders now open in Path Finder while it is running, when the helper app OpenInFileViewer.app is installed
- v1.0.1 (2026-09-27) Unsaved documents now stop with an alert. Fixed an already hidden "Guides Preview for Trim View" layer being shown after the export. Alerts now switch between Japanese and English
