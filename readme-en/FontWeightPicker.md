# Compare weights of similar fonts with samples and apply one

[![Direct](https://img.shields.io/badge/Direct%20Link-FontWeightPicker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/FontWeightPicker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FontWeightPicker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that lists the weights of the selected text's font and of families with similar names, and applies the font you choose while you compare samples
- To step up or down one weight right away, use [FontWeightUp / FontWeightDown](FontWeightUp.md)

<img alt="The font and weight dialog" src="../png/ss-896-1072-144-20260928-062907.png" width="50%" />

### Main Features

- Font list on the left, weights on the right
  - The right side lists the weights in the same series (italic, widths such as Condensed), lightest first
  - Weights used in the selected text are dimmed and cannot be chosen
  - Choosing a radio button previews it on the selected text right away
- Related fonts: families sharing the first word (Bebas Neue and Bebas Kai for Bebas Neue Pro) or containing the core name (Shin Go ProN, UD Shin Go, etc. for A-OTF Shin Go Pr6N)
- Weight samples: a black sample of each weight in a column to the right of the selected text, with the weight name beside it (the current weight level with the text, lighter above, heavier below)
  - Closing with OK and Keep Samples leaves the samples and weight names as the group "weight-samples"
- Cover background in white: a translucent white rectangle behind the samples fades other objects; a black copy of the selected text sits on top
- Fit to window: zooms so the selected text and the samples fit
- Weights are judged the same way as [TypefaceSampler](TypefaceSampler.md)

### Usage

1. Select text frames or groups (or select characters with the Type tool)
2. Run the script
3. Choose a font on the left and a weight on the right, then click OK (Cancel restores the original fonts and view)
   - OK and Keep Samples applies the font and also keeps the samples and weight names as a group at the top of the selected text's layer (available only while samples are shown)

### Options

| Option | Description | Default |
|---|---|---|
| Show Related Fonts | When off, only the selected family is listed | On |
| Show PostScript Names | Shows PostScript names (such as BebasNeuePro) in the font list | Off |
| Show Weight Samples on the Right | Places samples and weight names on a temporary layer | On |
| Cover Background in White [%] | Opacity of the white rectangle | On, 85% |
| Fit to Window [%] | Size relative to the window | On, 65% |

### Notes

- The list is based on the font of the first character; the chosen font is applied to every selected character
- Samples and the white rectangle are created on the temporary layer "// weight-preview" and removed when the dialog closes (closing with OK and Keep Samples leaves the samples and weight names)
- Composite fonts are not listed

### Article

- [DTP Transit Annex on note (Japanese)](https://note.com/dtp_tranist/n/n255437cfdba0)

### Update History

- v1.1.4 (2027-01-02): The dialog now shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.1.3 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20260928): Initial version
- v1.0.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.2 (20260928): The button row is now built with the shared part
- v1.0.2 (20260928): Target collection now uses the shared part
- v1.0.3 (20260929): Dialog opacity changed to 98%
- v1.0.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.0.5 (20260930): Button rows with only right-side buttons are now centered
- v1.0.6 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.0.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.0.8 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.0.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.10 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.11 (2026-11-08) Weight detection now matches TypefaceSampler v1.4.13 (run-together styles such as BoldItalic and LtIt, abbreviations and terms such as Hv, Dm, SemiLight and UltraBold, Chinese and Korean style names and full-width "Ｗ３" are recognized; YoOne, FOT-芯・鉛筆, MLチョコレート and Othoro Pro follow their own family order)
- v1.1.0 (2026-11-08) Added the OK and Keep Samples button: applies the font and keeps the weight samples and weight names as a group on the selected text's layer
- v1.1.1 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.2 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)

### Script info

- Version: v1.0.9
