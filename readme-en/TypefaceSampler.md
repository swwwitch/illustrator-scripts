# List fonts in weight order by category and instantly create font samples

[![Direct](https://img.shields.io/badge/Direct%20Link-TypefaceSampler.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fonts/TypefaceSampler.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/TypefaceSampler.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Groups the fonts available in Illustrator by family (`font.family`), orders each group by weight and style, and lays them out on the artboard. Keyword, weight and style-category filters let you build a specimen sheet for just the range you need.

<img alt="" src="https://www.dtp-transit.jp/images/ss-776-1010-72-20250713-082053.png" width="70%" />

### Main Features

- Grouping by family, with each group sorted by a weight/style score
- Keyword search with AND / OR / NOT / prefix matching
- Checkbox filters for weight (5 ranks) and style category (5 groups)
- Selectable output: font name + weight/style, PostScript name, alphabet sample, numeral sample, or custom text
- Japanese and English UI

### Usage

1. Run the script with a document open.
2. Set the keyword, the output content and the filters in the dialog.
3. Press OK — the samples are drawn from the top-left of the active artboard.

Running without a keyword, weight or style filter targets every installed font, so a confirmation dialog appears first. Depending on how many fonts are installed, this can take a long time.

Column widths and row heights follow the content, so families with many weights and long sample strings do not overlap.

### Options

**Keyword**

The search covers `font.name`, `font.family` and `font.style`.

| Syntax | Meaning | Example |
| --- | --- | --- |
| space, `,` | OR (matches any) | `Helvetica Futura` |
| `+` | AND (matches all) | `DIN+Bold` |
| `^` | Prefix match | `^DIN` |
| `-` | Exclude (NOT) | `Helvetica -Now` |
| `"…"` | Phrase match ignoring spaces and hyphens | `"Helvetica Neue"` |

Full-width spaces and commas are handled as well, and the forms combine (for example `^DIN+Bold -Condensed` means: starts with DIN, contains Bold, does not contain Condensed).

**Output content**

| Item | What is drawn |
| --- | --- |
| Font Name + Weight/Style | `font.family` and `font.style` |
| PostScript Name | `font.name` |
| The quick brown fox… | Alphabet sample |
| 1234567890 | Numeral sample |
| Custom | The text in the input field |

**Display options**

| Item | Description |
| --- | --- |
| Weight Count | Appends the number of fonts to the category name |
| Weight List | When off, draws only the category names in a single column, set in that category's lightest weight |
| Columns | Number of columns of categories (the ∧∨ buttons and arrow keys step the value, shift snaps to the next multiple of 10) |
| Debug Score | Appends the sort score (only for the Font Name + Weight/Style output) |

**Weight**

Classifies `font.style` into five ranks. Numeric styles such as `W3` / `W600` and leading-number styles such as `25 Ultra Light` are supported.

| Rank | Example styles |
| --- | --- |
| Hairline / Thin | Hairline, Hair, Ultra Thin, Thin |
| Light | Ultra Light, Extra Light, Light |
| Regular | Book, Normal, Regular, Roman |
| Medium / SemiBold | Medium, SemiBold, DemiBold |
| Bold / Black | Bold, Extra Bold, Heavy, Black, Ultra |

**Style**

Classifies by the decoration words found in `font.style`. A font can fall into more than one category.

| Category | Matching words |
| --- | --- |
| Basic | Text, Headline |
| Condensed | Cond, Condensed, Compressed, Comp (not Compact) |
| Expanded | Expanded, Extended |
| Display / Special | Compact, Display |
| Size / Proportion | Micro, Low, Wide |

If nothing is checked in a group, that filter is ignored. When both groups have selections, they combine with AND — only fonts satisfying both are kept.

### Notes

- Running without any filter can cover several thousand faces and take a long time.
- Basic only matches fonts whose `font.style` contains Text or Headline; ordinary Regular and Bold cuts do not qualify.
- Fonts that cannot be applied are skipped and logged to the ExtendScript console.
- Missing fonts (placeholder entries for fonts that a document uses but that are not installed) are left out.

### Article

- [Listing fonts by category in weight order to build a specimen sheet in one step (Japanese)](https://note.com/dtp_tranist/n/n103ac6622657)

### Update History

- v1.4.17 (2027-01-02): The dialog now shows the script name and version at the bottom left and "DTP Transit" at the bottom right
- v1.4.16 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20250420): Initial version
- v1.3.0 (20250508): Improved evaluation logic and filter features
- v1.3.1 (20250706): Localization adjustments
- v1.3.2 (20260902): Added weight and style-category filters (merged TypefaceSampler-text.jsx)
- v1.3.4 (20260922): Columns and rows now fit their contents (no more overlaps); fixed weight detection for styles such as Ultra Condensed, quoted keyword search and full-width commas; missing fonts are left out
- v1.4.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.4.1 (20260927): "Hair" (as in Aktiv Grotesk) is now judged as the thinnest weight
- v1.4.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.4.3 (20260928): The button row is now built with the shared part
- v1.4.4 (20260929): Dialog opacity changed to 98%
- v1.4.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.4.6 (20260930): Button rows with only right-side buttons are now centered
- v1.4.7 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.4.8 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.4.9 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.4.10 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.4.11 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.4.12 (2026-10-29) Rewrote a nested ternary as if/else so fonts within a family sort correctly
- v1.4.13 (2026-11-08) Improved weight detection: run-together styles such as BoldItalic and LtIt, abbreviations and terms such as Hv, Dm, Rg, SemiLight, UltraBold and ExtraHeavy, Chinese and Korean style names (PingFang, Apple SD Gothic Neo, etc.) and full-width "Ｗ３" are now recognized. YoOne and YoOrganic (Bk, Ut, Ft), FOT-芯・鉛筆 (H to 2B), MLチョコレート (SemiMelt, Melt) and Othoro Pro (Book) follow their own family order
- v1.4.14 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.15 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
