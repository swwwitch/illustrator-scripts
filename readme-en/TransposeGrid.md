# Infer rows and columns and transpose them

[![Direct](https://img.shields.io/badge/Direct%20Link-TransposeGrid.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/alignment/TransposeGrid.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TransposeGrid.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Infers rows and columns from the selected objects, tolerating gaps, estimates the original pitch, and transposes the grid (rows to columns and back).
Transposing a single row into a single column, and vice versa, is supported.
Even a selection that is not neatly aligned is resolved into rows and columns within a tolerance, then re-laid out from the top-left.

### Article

[Swap rows and columns of objects arranged in a matrix with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/nb5600abd495a)

### Update History

- v1.1.5 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1 (2026-01-26): Added support for single-row and single-column selections
- v1.1.2 (2026-09-25): Added English messages and reworded the alerts
- v1.1.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.1.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
