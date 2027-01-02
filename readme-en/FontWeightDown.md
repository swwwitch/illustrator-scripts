# Switch the selected text to the next lighter weight

[![Direct](https://img.shields.io/badge/Direct%20Link-FontWeightDown.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/FontWeightDown.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FontWeightDown.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Switches the font of the selected text to the next lighter weight in the same family. Use [FontWeightUp](FontWeightUp.md) to go heavier, or [FontWeightPicker](FontWeightPicker.md) to choose a weight by comparing samples.

### Main Features

- Switches to the next lighter style within the same family and series (italic, widths such as Condensed)
- Mixed fonts are each stepped down by one weight
- Works on text inside groups and on characters selected with the Type tool
- Weights are judged the same way as [TypefaceSampler](TypefaceSampler.md)

### How to Use

1. Select text or groups (or select characters with the Type tool)
2. Run the script (no dialog box appears)

### Notes

- Composite fonts and the lightest weight of a family are left unchanged; those fonts are listed at the end
- Fonts listed as separate families are treated as one family when registered, thin to heavy, in `FAMILY_GROUPS` at the top of the script (sw-L / sw-R / sw-B / sw-H are registered)
- Characters are rewritten one by one, so long text may take a while

### Article

- [DTP Transit Annex on note (Japanese)](https://note.com/dtp_tranist/n/n255437cfdba0)

### Update History

- v1.0.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.3 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.2 (2026-11-08): Weight detection now matches TypefaceSampler v1.4.13
- v1.0.1 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-09-28): Initial version
