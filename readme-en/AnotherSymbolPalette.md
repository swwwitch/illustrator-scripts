# Place symbols by clicking samples in a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-AnotherSymbolPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/symbol/AnotherSymbolPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AnotherSymbolPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A persistent palette that shows the document's symbols as samples. Click a sample to place one instance at the center of the active artboard.

### Features

- Shows the symbols of the active document as samples (scrolls when there are many)
- Click a sample to place one instance, which is then selected
- Two sample sizes, Thumbnails and Large Thumbnails
- White, gray or black backdrop for the samples

### Usage

1. Open a document that has symbols and run the script.
2. Click a sample. The symbol is placed at its original size at the center of the active artboard.
3. After switching documents, or adding or changing symbols, click Refresh.

### Options

- View: the size of the samples. Thumbnails (default) shows 5 x 5 and Large Thumbnails 3 x 3. The palette keeps its size
- Backdrop: the color behind the samples, useful for white symbols. It does not affect the placed symbols
- Refresh: reads the symbols of the active document again

### Notes

- Symbols are placed on the active layer. Nothing is placed when the layer is locked or hidden.
- Hover over a sample to see the symbol's name.
- To make the samples, the script briefly opens a working document and closes it without saving. It also adds and removes a temporary layer in your document, which may appear in the undo history.
- Samples are made for up to 300 symbols. The rest appear as blank cells.
- In rare cases Illustrator does not return a symbol's name, and that symbol is not listed. Reopening the document fixes this.
- The palette position, the view and the backdrop are remembered until Illustrator quits.
- Esc also closes the palette.
- Tested with Illustrator 2027.

### Update History

- v1.1.0 (2027-01-01) Added Large Thumbnails to View. Moved the samples closer together. Shortened the Japanese status messages to fit
- v1.0.0 (2027-01-01) First release
