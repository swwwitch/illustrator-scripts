# Back-calculate the leading percentage from the current leading

[![Direct](https://img.shields.io/badge/Direct%20Link-AutoLeadingCalc.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/AutoLeadingCalc.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AutoLeadingCalc.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Back-calculates the leading percentage from the selection's current (absolute) leading and
font size, then applies it as the paragraph's auto-leading amount. Standalone extract of the
"Auto-calc" button in TypeBasicsPalette.jsx — no dialog is shown; it applies to the selection
in place, including text inside groups and range selections in text-edit mode.

### Script info

- Version: v1.0.2

### Update History

- v1.0.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.1 (2026-09-19): Renamed the label lookup to getLabel() (no change in behavior)
- v1.0.2 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
