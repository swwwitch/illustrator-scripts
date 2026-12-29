# Apply Free Distort from icon presets

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartFreeDistort.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/SmartFreeDistort.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartFreeDistort.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

This script applies Illustrator's Free Distort live effect to selected objects. Choose from 18 icon-based trapezoid, parallelogram, triangle, and diagonal presets.

Adjustable presets support amount and strength controls, with an Undo-based preview for checking the result before applying the effect.

<img alt="The Smart Free Distort dialog" src="../png/ss-744-1044-144-20260918-134524.png" width="50%" />

### Main features

- Shape icons for every preset
- Four trapezoid presets
- Eight parallelogram presets (four fixed corners by two axes)
- Four triangle presets
- Two diagonal presets
- Adjustable amount from `0%` to `49%`, shown alongside the effective value
- Weak, Normal, and Strong strength options
- Undo-based preview
- Application to multiple selected objects
- Japanese and English UI

### Usage

1. Select the objects to distort.
2. Run `SmartFreeDistort.jsx`.
3. Choose a preset in the dialog.
4. For a trapezoid or parallelogram preset, set the amount and strength under Adjust.
5. Enable Preview if you want to check the result.
6. Click OK to apply the live effect.

### Presets

| Type | Presets | Amount and strength |
| --- | ---: | --- |
| Trapezoid | 4 | Used |
| Parallelogram | 8 | Used |
| Triangle | 4 | Not used |
| Diagonal | 2 | Not used |

### Strength

| Setting | Factor |
| --- | ---: |
| Weak | 0.25 |
| Normal | 0.5 |
| Strong | 1.0 |

The readout below the slider shows the slider value and, in parentheses, the effective amount: the slider value times the factor above, doubled again for the parallelogram presets.

When the selection contains text, Weak is selected by default to reduce distortion of the letterforms.

### Notes

- Compatible with Illustrator 2024–2026.
- Selection entries that cannot receive a live effect are excluded.
- For multiple selected objects, the same live effect is applied to each object individually.
- Preview uses Illustrator's Undo history. Mixing it with other operations may produce an unexpected history state.
- Amount and strength settings are ignored by the triangle and diagonal presets.
- The screenshot above shows the Japanese UI.

### Article

[Apply Free Distort easily with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/n15a7ae196a23)

### Changelog

- v1.5.16 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.5.15 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.5.14 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.5.13 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.5.12 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.5.11 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.5.10 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.5.9 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.5.8 (2026-09-29): Dialog opacity changed to 98%
- v1.5.7 (2026-09-28): The button row is now built with the shared part
- v1.5.6 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.5.5 (2026-09-18): Revised the UI wording (Weak/Normal/Strong strength, a percent amount readout with the effective value, and concrete tooltips for the triangle, diagonal and parallelogram presets), added tooltips, and fixed target resolution after the preview is reverted along with the undo-boundary cleanup
- v1.5.4 (2026-07-21): Added Japanese and English READMEs and linked them from the script's basic information
- v1.5.3 (2026-07-21): Updated the overview for the current preset count and application flow
- v1.5.2 (2026-07-21): Improved preview cleanup, target detection, and partial-application reporting
- v1.5.1 (2026-07-21): Added icons for every preset and expanded parallelograms to eight presets
- v1.5.0 (2026-07-21): Refined preview handling, target filtering, and preset definitions
- v1.1.1 (2026-04-24): Initial version
