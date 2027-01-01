# Place symbols by clicking samples in a palette

[![Direct](https://img.shields.io/badge/Direct%20Link-AnotherSymbolPalette.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/symbol/AnotherSymbolPalette.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AnotherSymbolPalette.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

A persistent palette that shows the document's symbols as samples. Pick a sample to place it at the center of the window or to replace the selected objects with it.

### Features

- Shows the symbols of the active document as samples (scrolls when there are many), which can be filtered by name
- Shows how many times the chosen symbol is used in the document
- Pick a sample and place one instance, which is then selected
- Replace the selected objects, one or many, with the chosen symbol
- Switch every instance of the selected symbols to another symbol, keeping their transformations
- Place the chosen symbol on each selected anchor point
- Select every instance of the same symbols as the selected ones
- Reset the size and angle of the selected symbols
- Rename changes the names of all symbols or the selected ones at once
- Find & Replace Text changes the text inside the selected symbols, keeping its formatting
- List the symbols with the same artwork and merge them, switching their instances too
- List the unused symbols and delete them
- Make Symbol opens the dialog of the [script that turns the selected objects into symbols](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SymbolizeEach.md). New symbols are added to the samples by themselves
- Make & Replace opens the dialog of the [script that makes a symbol and replaces every matching object](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SymbolizeAndReplace.md)
- Break Link opens the dialog of the [script that turns symbols into regular objects](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/AiBreakLink.md)
- Picks up document switches and added, deleted or renamed symbols when you click the palette
- Create List opens the dialog of the [script that makes a Symbol List artboard](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-en/SymbolListBuilder.md)
- Two sample sizes, Thumbnails and Large Thumbnails
- White, gray or black backdrop for the samples

### Usage

1. Open a document that has symbols and run the script.
2. Click a sample to choose a symbol. The number of its instances appears below the samples. When there are many symbols, type part of a name in Filter.
3. Click Place, or double-click the sample, to place it at its original size at the center of the window (the center of the visible area). Option-click Place to use the center of the active artboard.
4. To replace objects, select them in the document and click Replace. Option-click to scale the symbol to fit each object. Shift-click to switch every instance of the selected symbols in the document, keeping their transformations.
5. To place symbols on anchor points, select the points and click To Anchors. When a whole path is selected, every anchor point is used.
6. To undo the transformation of symbols, select them in the document and click Reset. Option-click to return the opacity to 100% as well.
7. To select every instance of a symbol, select one of them and click Select Same. With no symbol selected, the symbol chosen in the samples is used.
8. To turn objects into symbols, select them in the document and click Make Symbol. To replace every matching object in the document as well, click Make & Replace.
9. To turn symbols into regular objects, select them in the document and click Break Link.
10. To rename symbols, click Rename, then set the target and the rule. The list shows the new names.
11. To replace text inside symbols, select them in the document and click Find & Replace Text. The text in the symbol is already filled in both Find and Replace, so edit the part to change in Replace. Only one text is replaced at a time; when there are several, choose one in Target. With no symbol selected, the symbol chosen in the samples is used.
12. To combine symbols with the same artwork, click Merge Duplicates. Each symbol on the left is merged into the one on the right, so compare the samples and check the ones to merge.
13. After switching documents, or adding, deleting or renaming symbols, click the palette and it reloads by itself. After editing only the artwork of a symbol, click Refresh.

### Button groups

- Standard: Place, Replace, Reset, Make Symbol, Break Link, Select Same, Delete Unused
- Options: Make & Replace, Create List, Rename, To Anchors, Find & Replace Text, Merge Duplicates

### Rename Symbols options

- Apply To: All or Selected Symbols. Selected Symbols means the symbols selected in the document, or the one chosen in the samples when none is selected
- Find and Replace: replaces text in the current names (case-sensitive)
- Name: optional. Used instead of the current names; Find and Replace are then ignored
- Prefix and Suffix: text added before and after the name
- Add numbers at the end: adds 01, 02... in the order of the symbols
- _2, _3... is added when a name is already used by another symbol

### Display settings

- Filter: optional. Shows only the symbols whose names contain the text (not case-sensitive). The chosen symbol is deselected when it is filtered out, and the field is cleared when you switch documents
- View: the size of the samples. Thumbnails (default) shows 5 x 3 and Large Thumbnails 3 x 2. The palette keeps its size
- Backdrop: the color behind the samples, useful for white symbols. It does not affect the placed symbols
- Refresh: reads the symbols of the active document again

### Notes

- Place and To Anchors use the active layer. Nothing is placed when the layer is locked or hidden.
- Replace centers the symbol on each object and keeps the stacking order, inside groups too. The symbol keeps its original size and does not take over the size or angle of the replaced object.
- Option-clicking Replace scales the symbol, keeping its proportions, to the largest size that fits the replaced object. The angle is not taken over.
- Shift-clicking Replace keeps the size, angle and opacity of each instance and aligns the centers. Locked or hidden instances, and instances inside other symbols, do not change.
- The number of instances includes locked and hidden ones, but not those inside other symbols.
- A clipping group is replaced as a whole, centered on its mask. A clipping path selected by itself is not replaced.
- Reset runs Reset Transformation of the Symbols panel. The registration point, opacity and name do not change. Option-clicking also returns the opacity of the symbols to 100% (the opacity of a group itself does not change). Symbols inside groups are included.
- Select Same includes instances inside groups. Locked or hidden instances are not selected.
- Delete Unused lists the symbols with samples. Clear the ones to keep. Symbols used inside other symbols, or by hidden or locked instances, are not listed. A symbol used inside one you keep is not deleted even when checked. Use Undo to bring symbols back.
- Find & Replace Text changes every instance of the symbols, including the ones not selected. It is case-sensitive. For long text or text with line breaks, the fields are taller and accept line breaks. Paragraph breaks and forced line breaks are told apart; a forced line break is shown as @#. The Paragraph Break and Forced Line Break buttons insert them at the cursor (Shift+Enter also inserts a forced line break). A replacement that would leave the text empty is not allowed. Text in symbols nested inside the symbol is not changed, and neither are copies of the symbol nested inside other symbols.
- Find & Replace Text rebuilds the symbols. The position and transformation of the instances and the registration point are kept, but other symbol options such as 9-slice scaling return to their defaults, and the symbol moves to the end of the Symbols panel. In rare cases Illustrator leaves an extra "New Symbol" behind.
- Merge Duplicates looks for symbols whose size, path shapes, fills, strokes and text are the same. Symbols that differ only in size, or share only a similar name, are not listed. The one with the shorter name is kept (the earlier one when the lengths are equal). Locked and hidden instances are switched too, keeping their positions and transformations.
- Scripts cannot read effects, or fills and strokes stacked in the Appearance panel, so Merge Duplicates also compares the samples. Pairs whose samples are not exactly the same start unchecked (the samples can differ slightly even for the same artwork). Symbols with embedded images and the like are listed only when their samples match. Differences in symbol options such as 9-slice scaling are not checked.
- When a symbol to be merged is also used inside another symbol, only its instances are switched and the symbol itself is kept.
- To use Make & Replace with several objects selected, all of them must be groups. No symbol is made when nothing else matches.
- Create List needs SymbolListBuilder.jsx, Make Symbol needs SymbolizeEach.jsx, Make & Replace needs SymbolizeAndReplace.jsx, and Break Link needs AiBreakLink.jsx, in the same folder as this script.
- Hover over a sample to see the symbol's name.
- To make the samples, the script briefly opens a working document and closes it without saving. It also adds and removes a temporary layer in your document, which may appear in the undo history.
- Samples are made for up to 300 symbols. The rest appear as blank cells.
- In rare cases Illustrator does not return a symbol's name, and that symbol is not listed. Reopening the document fixes this.
- The palette position, the view and the backdrop are remembered until Illustrator quits.
- Esc also closes the palette.
- Tested with Illustrator 2027.

### Credits

To Anchors is based on the idea of [Dup At Selected Anchors](https://github.com/shspage) by Hiroyuki Sato.

### Update History

- v1.10.0 (2027-01-01) Added Merge Duplicates, which combines symbols with the same artwork. Shift-clicking Replace now switches every instance of the selected symbols, keeping their transformations. Added Filter and the number of instances of the chosen symbol. Replace in the Find & Replace Text dialog now starts with the same text as Find. Moved the scrollbar of the Delete Unused list to the right edge
- v1.9.2 (2027-01-01) Fixed clicks on Find & Replace Text, Delete Unused and other buttons sometimes being ignored. Paragraph breaks and forced line breaks are now told apart; a forced line break is shown as @#. Added the Paragraph Break and Forced Line Break buttons. Place is now the default button
- v1.9.1 (2027-01-01) Removed the list from the Find & Replace Text dialog. When there are several texts, choose one in Target. The fields grow for long text and text with line breaks, and accept line breaks
- v1.9.0 (2027-01-01) Added Find & Replace Text, which changes the text inside the selected symbols and keeps its formatting
- v1.8.0 (2027-01-01) Option-clicking Reset now returns the opacity to 100% as well. Put Place, Replace and Reset in one row to reduce the height of the palette. Moved View, Backdrop and Refresh above Standard
- v1.7.0 (2027-01-01) Option-clicking Place now places the symbol at the center of the active artboard
- v1.6.1 (2027-01-01) Merged the Special and Rare but Handy panels into Options and moved Delete Unused to Standard. Renamed List to Create List
- v1.6.0 (2027-01-01) Delete Unused now lists the symbols first, so you can keep some of them. Reset now uses Reset Transformation of the Symbols panel and is much faster
- v1.5.0 (2027-01-01) Added Delete Unused, which deletes every unused symbol. Made the sample area shorter to reduce the height of the palette
- v1.4.0 (2027-01-01) Added Make & Replace, which makes a symbol and replaces every matching object with it. Grouped the buttons into three panels: Standard, Special, and Rare but Handy
- v1.3.0 (2027-01-01) Added Rename, which renames all symbols or the selected ones at once. Added Make Symbol, which opens the dialog of SymbolizeEach. New symbols are added to the samples by themselves
- v1.2.0 (2027-01-01) Added Replace, which swaps the selected objects for the chosen symbol (Option-click to fit each object's size). Symbols are now placed at the center of the window instead of the artboard. Clicking a sample now only selects it; use Place or double-click to place it. Added List, which opens the dialog of SymbolListBuilder. Added To Anchors, which places the symbol on the selected anchor points, Reset, which restores the size and angle, and Select Same, which selects every instance of a symbol. Added Break Link, which opens the dialog of AiBreakLink. The palette now reloads by itself when you click it after the document or its symbols have changed
- v1.1.0 (2027-01-01) Added Large Thumbnails to View. Moved the samples closer together. Shortened the Japanese status messages to fit
- v1.0.0 (2027-01-01) First release
