# Import a page range from a PDF/AI file

[![Direct](https://img.shields.io/badge/Direct%20Link-PDFAIImporter.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/files/PDFAIImporter.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PDFAIImporter.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Imports a PDF or AI file over a given page range and places the pages on the current or a new document. The pages can be laid out as one artboard each, or placed as objects without adding artboards. Landscape spreads can be split left and right.

It is meant for arranging multiple pages in a grid or building a contact-sheet style overview. Placed pages can also be given a stroke.

<img alt="The PDF/AI Placement dialog" src="../png/ss-824-922-144-20260919-052148.png" width="40%" />

### Features

- Choose all pages, the first page only, or a custom range (for example `1-10` or `1,3,5`)
- Estimates the total page count of the source file and shows "pages to place / total pages"
- Running the script with a placed image selected picks up its linked file as the default source
- The file dialog offers PDF and AI files only
- Two placement methods: per artboard, or ignoring artboards
- Setting a column count arranges the pages in a grid; Auto wraps at the row width limit
- Shows the number of rows the given column count needs
- Adjustable gap between pages, whose meaning follows the placement method
- Scale can be set when ignoring artboards
- PDF crop box selection (Art / Crop / Trim / Bleed)
- Landscape pages can be treated as spreads and split left and right; the even-page side is set from the PDF binding direction
- The dialog shows a thumbnail of the placement layout. It redraws as you change the pages, placement method, columns, gap, scale, crop or spread splitting (each page's size is read from the PDF file; not shown for PDFs with compressed page data)
- Destination: the current document or a new one (with its color mode)
- Adds a stroke to the placed pages, with optional rounded corners
- Centers the whole layout on the canvas
- Fits the view to the result once placement finishes
- Shows progress in a palette while importing many pages
- Numeric fields step with the stepper buttons and arrow keys (Shift snaps to the next multiple of 10)
- Japanese and English UI

### Usage

1. Open the document you want to place into.
2. Run `PDFAIImporter.jsx`.
3. Choose a PDF or AI file with the file button. (If you ran the script with a placed image selected, its linked file is used as the default.)
4. Set the pages, placement method, destination, layout, options, spreads and stroke.
5. Click OK. The dialog closes first, then placement begins.

### Options

| Item | Default | Description |
| --- | --- | --- |
| Pages | All Pages | All pages / first page only / custom pages. Custom pages accept formats such as `1-10` or `1,3,5` |
| Placement Method | Per Artboard | Per Artboard creates an artboard matching each page size and places it at 100%. Place as Objects adds no artboards |
| Destination | Current document | Current document or new document. A new document also takes a color mode (CMYK / RGB, defaulting to the current document's) |
| Columns | Auto | Columns per row. Auto wraps once a row exceeds about 7,920 pt (about 2,794 mm). Entering 0 or less resets the field to Auto |
| Rows | - | Rows needed for the given column count. Dimmed while Columns is Auto or spreads are split, because the count is not fixed |
| Gap | 100 pt | Gap between artboards, or between placed objects when ignoring artboards |
| Scale | 100% | Placement scale. Active only when Place as Objects is selected |
| Crop to | Crop | Which PDF box the pages are placed from. Not used for AI files |
| Split left and right | Off | Treats pages wider than 1.2 times their height as spreads and lays them out as two halves. With Place as Objects, each half becomes an object cut out with a clipping mask |
| Even pages | Right | Which side the even pages go to when a spread is split. Set from the PDF binding direction when a file is chosen |
| Stroke | None | None, or Add stroke: builds a clipping mask from the page's bounding rectangle and strokes it |
| Round corners | Off (3) | Available only when a stroke is added. Uses the current ruler unit |

Numeric fields step with the stepper buttons and arrow keys, to the next whole number rather than by 1 (1.5 → 2; Shift snaps to the next multiple of 10). Stepping up while Columns shows Auto sets it to 1, and stepping down from 1 returns it to Auto.

### Notes

- The panels below the source file stay disabled until a source file is chosen.
- The whole layout is centered on the largest canvas area.
- Per Artboard reuses the active artboard for the first page. Running the script on an existing working document moves that artboard to the layout position.
- The total page count is estimated by scanning the file, so some PDF structures cannot be read. When the count is unavailable, only the first page is placed.
- Pages that cannot be placed are skipped, and a single notice is shown at the end.
- AI files always use the Crop box. The preference in effect before the run is restored when placement finishes.
- For print-ready PDFs with crop marks or bleed, use Trim so each spread splits at the finished page edge.
- A new document's raster effects resolution is fixed at 300 ppi.
- Progress appears in its own palette after the dialog closes. Some environments may not show the palette, but placement still runs.

### Article

https://note.com/dtp_tranist/n/n42595650216f

### Changelog

- v1.4.7 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.4.6 (2026-12-30) Fixed page numbers in the thumbnail being measured at the wrong size, which put them off center or left them out even when they fit (shared part updated)
- v1.4.5 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.4.4 (2026-12-07) The total page count is now read from the PDF page tree, so it is found for more PDFs. Choosing a file no longer places it temporarily, so it works even when the active layer is locked. Page sizes before placement are also read from the PDF where possible (only the other pages are placed temporarily, on a temporary layer), which shortens placement. Only the crop preference that takes effect (CropTo) is changed, and the import page number is restored after placing. A selected placed image that is not a PDF or AI file is no longer taken as the source file. The page count alert no longer appears twice. When placing into the current document, OK now warns if the active layer is locked or hidden (the dialog stays open). The thumbnail tooltip no longer calls Art approximate (its sizes match the placed pages)
- v1.4.3 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.4.2 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.4.1 (2026-11-15) The thumbnail now reads each page's boxes (crop, trim, bleed, media, rotation) from the PDF file instead of placing pages temporarily to measure them. Nothing is placed while the dialog is open, and PDFs with mixed page sizes are drawn page by page. The thumbnail is not shown for PDFs whose page data is compressed (object streams)
- v1.4.0 (2026-11-15) Added a thumbnail of the placement layout to the dialog. It redraws as you change the settings and labels split spread halves with their side, such as 3L and 3R. For the thumbnail, pages 1 and 2 are briefly placed to measure their size when a file is chosen or the crop changes
- v1.3.10 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.9 (2026-10-29) With the ruler unit set to Ha (H), unit labels now read "H" instead of "Q" (unit handling unified)
- v1.3.8 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.3.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.3.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.3.4 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.3.3 (2026-09-30): Button rows with only right-side buttons are now centered
- v1.3.2 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.3.1 (2026-09-29): Dialog opacity changed to 98%
- v1.3.0 (2026-09-29): Merged in PDFAISpreadImporter.jsx: spread splitting (with the even-page side set from the binding direction), crop box selection and placing into a new document
- v1.2.2 (2026-09-28): The button row is now built with the shared part
- v1.2.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.2.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.1.2 (2026-09-19): Run placement after the dialog closes, add the row count readout, move Scale to its own Options panel, remove duplicate page measurement, fix restoring the crop preference
- v1.1.1 (2026-06-14): Internal restructuring
- v1.1.0 (2026-04-13): Added stroke and rounded corners
- v1.0.0 (2026-04-13): Initial release
