# Create samples of swatches and graphic styles

[![Direct](https://img.shields.io/badge/Direct%20Link-SwatchStyleSampler.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/SwatchStyleSampler.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SwatchStyleSampler.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Creates samples by filling rectangles, one per swatch, with the swatches of Illustrator's bundled swatch libraries (patterns and gradients) or of the document.
Several libraries can be chosen; one block per library is stacked vertically.
The Graphic Styles tab creates samples by applying the styles of the bundled graphic style libraries, one by one, to copies of the selected text.

### Main Features

The dialog box has two tabs, Swatches and Graphic Styles. It opens on Graphic Styles when text is selected, and on Swatches otherwise.

#### Swatches

- Choose where the swatches come from: Library or Document
- For Document, choose Selected Swatches (those selected in the Swatches panel) or All Swatches. Swatches of any kind are used: colors, patterns and gradients ([None] and [Registration] are skipped)
- For Library, choose the kind: Patterns, Patterns (Classic), Gradients or Gradients (Classic) (dimmed for Document)

#### Libraries (right column)

- The libraries of the chosen kind are listed with checkboxes, in the same order as Illustrator's Open Swatch Library menu (the classic kinds have dividers between groups such as Basic, Nature and Decorative)
- One block of samples is created for each checked library, stacked vertically (blocks are spaced twice the Spacing)
- Option-click a library to check only that one (Option-click again to check all)
- Select All / Deselect All toggle the checkboxes of the list shown. The count shows "checked / total"

#### Rectangle

- Set the size with Width and Height (the link icon links them)
- Set the gap between the rectangles with Spacing
- Ten rectangles per row, then wrap

#### Stroke

- Set Weight (0 for no stroke)
- Click the Color swatch to choose the stroke color with Illustrator's Color Picker (black by default)

#### Add Text

- Library Name (Document Name) adds the library name (the document name for document swatches) above the top-left rectangle of each block (14 pt)
- Swatch Name adds the swatch name above each rectangle (5 pt)
- The font is Hiragino Sans W3 (HiraginoSans-W3), or the default font if it is not installed. Kerning is set to Metrics with proportional metrics on. In Japanese versions the mojikumi set is Tsume-gumi

#### Graphic Styles tab

- Duplicates the text selected when the script was run, applies one graphic style to each copy and lines them up. The original text stays as is (the first one is used when several texts are selected; text inside groups also works)
- Choose the kind, Graphic Styles or Graphic Styles (Classic), and check libraries in the list on the right (it works like the list on the Swatches tab)
- Set the gap between the texts with Spacing. Each row holds as many as fit the artboard width (up to 10)
- Library Name and Style Name add the names as text
- The samples are placed below the original text, centered horizontally on the artboard

#### General

- The rectangle and stroke settings belong to the Swatches tab. The preview on the Graphic Styles tab is Preview (Text Only), which draws the layout without applying the styles

- Preview (Rectangles Only) draws the layout of the rectangles in the document as you change the settings (on by default). The preview does not fill them; it draws only the rectangles, strokes and text (a 0.5 pt stroke when the weight is 0)
- Number fields can be changed with the up/down buttons and the arrow keys (Shift snaps to 10s, Option steps by 0.1). Width, height and spacing use the ruler units; the weight uses the stroke units
- Swatch samples are centered on the active artboard. On both tabs the samples are left selected
- The settings are kept until Illustrator quits (library checkboxes per kind)

### How to Use

1. Open the document for the samples (for Document > Selected Swatches, select swatches in the Swatches panel first). For graphic style samples, select the text to use.
2. Run the script.
3. Choose the source and kind, check libraries in the list on the right, set the rectangle, stroke and text options, and click OK.

### Notes

- Library swatches are read by opening the library .ai and closing it without saving, so a window opens briefly (Illustrator cannot suspend screen redraws or open a document hidden). The swatches read are added to the Swatches panel of the current document.
- When the document already has a swatch of the same name and kind, that swatch is used instead of importing (it is not replaced even if it differs from the library).
- Preview reads only the swatch names of the libraries and imports no swatches. The names are kept until Illustrator quits, so a library is opened only the first time it is shown after Illustrator starts (it is read again when the file changes). The swatches are imported and applied only on OK. Cancel removes everything drawn for the preview.
- When the current layer (or its parent) is locked or hidden, the samples are drawn on a new layer.
- The names of the classic folders in English versions of Illustrator (Patterns (Classic) and so on) have not been verified.
- The defaults can be changed at the top of the script: `DEFAULT_SQUARE_WIDTH`, `DEFAULT_SQUARE_HEIGHT`, `DEFAULT_SIZE_LINKED`, `DEFAULT_SQUARE_MARGIN`, `DEFAULT_STROKE_WIDTH`, `DEFAULT_ADD_TITLE`, `DEFAULT_SHOW_SWATCH_NAMES`, `DEFAULT_PREVIEW`; the count per row and the text with `SQUARES_PER_ROW`, `TITLE_FONT_SIZE`, `SWATCH_NAME_FONT_SIZE`, `TEXT_FONT_NAME`, `APPLY_TEXT_MOJIKUMI` (Tsume-gumi in Japanese versions).

- For graphic style samples, the character color is set to [None] before applying a style so that it does not cover the fills of the style. Styles without a fill or stroke (those meant to be added to other styles) keep the original character color. With styles made mainly of effects, such as drop shadows, the text takes the fill color of the style (gray, for example). Set `KEEP_CHARACTER_COLOR` to `true` at the top of the script to keep the character color.
- The graphic styles used are added to the Graphic Styles panel of the current document. When a different style of the same name exists, the new one gets a name such as "Soft 2".
- Styles whose effects spread far beyond the text, such as 3D or glows, may overlap the neighboring samples. Increase Spacing in that case. Styles that repeat or rotate copies always overlap other samples, because the copies are placed far from the text.
- Placing many effect-heavy styles at once can take a few minutes to draw (2 to 4 minutes for about 230 samples). Splitting the libraries into several runs is faster.
- In versions without a Graphic Styles (Classic) folder (such as 2026), all libraries are listed under Graphic Styles.

### Article

[Introduction article (Japanese)｜DTP Transit 別館](https://note.com/dtp_tranist/n/nbf88198f1581)

### Update History

- v1.2.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.2.2 (2026-12-25) Renamed the script from PatternSwatchSquares to SwatchStyleSampler
- v1.2.1 (2026-12-25) Fixed an issue where clicking OK on the Graphic Styles tab created swatch samples
- v1.2.0 (2026-12-25) Added the Graphic Styles tab, which creates samples by applying the styles of Illustrator's bundled graphic style libraries to copies of the text selected when the script is run
- v1.1.6 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.1.5 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.1.4 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.3 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.1.2 (2026-10-27) Fixed a "Target layer cannot be modified" error that could occur on OK (a swatch already in the document with the same name is reused; the others are imported through a temporary layer). The swatch names read for the preview are kept until Illustrator quits, so libraries are not opened again on later runs
- v1.1.1 (2026-10-27) Option-click in the library list checks only that library (again to check all). The checkboxes of kinds not shown are now remembered too. The text uses Metrics kerning with proportional metrics on, and the Tsume-gumi mojikumi set in Japanese versions. Fixed an MRAP error that could occur on OK. Renamed Margin to Spacing and Library Name to Library Name (Document Name)
- v1.1.0 (2026-10-27) Added a dialog box. Several of Illustrator's bundled swatch libraries (patterns and gradients, each with its classic set) can be checked in the list in the right column (one block per library, stacked vertically). Document swatches can be limited to Selected Swatches or All Swatches and are used regardless of kind. Added Width, Height (linked) and Spacing for the rectangles, Weight and Color for the stroke, Add Text (Library Name (Document Name), Swatch Name) and Preview (Rectangles Only). Fixed the position when the rulers use artboard coordinates
- v1.0.0 (2026-10-27) Initial release
