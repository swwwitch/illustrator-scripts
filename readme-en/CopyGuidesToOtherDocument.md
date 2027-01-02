# Copy guides to the other open document

[![Direct](https://img.shields.io/badge/Direct%20Link-CopyGuidesToOtherDocument.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/guide/CopyGuidesToOtherDocument.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CopyGuidesToOtherDocument.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

With two documents open, copies the guides in the frontmost document to the same positions in the other one.

### Main Features

- Pairs artboards that have the same number and size, and copies guides to the same position on the artboard
- Puts guides in a layer with the same name as the original (created if missing)
- Also copies locked guides
- Skips guides that already exist
- Reports the number of guides copied and of artboards that did not match

### How to Use

1. Open only the source and destination documents
2. Bring the source document to the front and run the script (no dialog box appears)

### Notes

- The script runs only when exactly two documents are open
- Guides on artboards whose number or size does not match are not copied
- Only guides whose center lies inside an artboard are copied
- Hidden guides are not copied
- To copy guides even when identical ones exist, set `SKIP_DUPLICATES` at the top of the script to `false`

### Update History

- v1.0.3 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.2 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.1 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-09-07): Initial version
