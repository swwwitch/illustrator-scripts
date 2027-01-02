# Fill the selected objects with a pattern

[![Direct](https://img.shields.io/badge/Direct%20Link-AiPatternFill.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/fx/AiPatternFill.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiPatternFill.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README-en.md)

---

### Overview

Pick a pattern from the basic patterns (dots, lines, checkerboard, gingham and more), the document's symbols, the pattern libraries bundled with Illustrator, or the pattern swatches of open documents, and fill the shape of the selected objects with it.
You can keep the original objects and place the pattern directly in front of them, or apply it to the originals themselves. This is the Illustrator-only version of [IdPatternFill](https://github.com/swwwitch/indesign-scripts/blob/main/readme-en/IdPatternFill.md) for InDesign.

### Features

- Five kinds of sources
  - Basic patterns: dots (grid, staggered, brick by row, brick by column, hexagon, random), diagonal lines (rising or falling), horizontal lines, vertical lines, wavy lines, zigzag, concentric circles, checkerboard, grid lines, grid lines with filled cells, grid lines with open corners, weave, herringbone, gingham, triangles, hexagons, honeycomb, diamonds, confetti, detailed confetti and confetti with round caps, with size, gap, color and background
  - Japanese patterns: seigaiha, fish scales, shippo, shippo (filled), asanoha, kikko, tsumiki, bishamon kikko, kagome, sayagata, raimon, ajiro, higaki, sankuzushi, hishi, irekobishi, waribishi, matsukawabishi, nami, tatewaku, fundo, fundo (filled), juji, kanoko, houndstooth, uroko, kazaguruma, yagasuri, samekomon (shark skin), amime (fishing net), kikko (filled), komochi kikko, tsumiki (striped), kagome (lines), kagome (double lines), koji, higaki (lines), kuginuki, umebachi, sakura, kiku, kikko (with flowers), kumi kikko and tomoe
  - Libraries: the pattern libraries bundled with Illustrator, including the classic ones
  - Symbols (in Document): pick one symbol of the current document and arrange it in a grid, staggered, brick by row, brick by column, hexagon or random layout
  - Pattern swatches of open documents
- Only dots, symbols, checkerboard and gingham squares, triangles, hexagons and diamonds that fit completely inside the object's shape are placed, so none are cut off at the edge (you can also keep those crossing the edge, cropped by the shape)
- Fits the ends of the pattern to the edges of the object
- Shows how many patterns the chosen source contains
- Click a sample to choose a pattern
- Patterns are previewed in the dialog, inside the selected object's shape
- Set the scale, angle and margin (a negative margin extends the pattern beyond the object)
- Optionally expand the pattern to regular paths, with nothing outside the shape and no overlaps
- Apply the pattern to the original object or to a copy
- Optionally make evenly spaced dots, lines, waves, zigzags, grid lines, the weave, herringbone, the honeycomb, the checkerboard, the gingham and all Japanese patterns into a pattern swatch
- Fill several objects at once
- Running the script again replaces the previous pattern (with Apply to set to Copy, it adds another in front of it)
- Lengths follow Illustrator's ruler units
- The settings confirmed with OK are remembered

### Usage

1. Select the paths or compound paths to fill (several objects and groups are fine). To fill the current artboard, select nothing
2. Run the script and choose a Source
3. Click a pattern sample (double-clicking is the same as OK)
4. Set the options and click OK

To change the pattern, select the resulting group (or object) and run the script again. With Apply to set to Original (default), the previous pattern is replaced. With Copy, the new one is added in front of it. With Pattern set to Expand (default), a copy is always used, so the new pattern is stacked in front.

### Options

#### Basic Pattern Settings (when the source is Basic Patterns)

- Diameter / Width / Square side / Side: dot diameter, width of a line, thread or confetti strip, side of a checkerboard or gingham square or of a triangle, or width of a hexagon between opposite sides, or of a diamond between its left and right corners (the label follows the selected pattern). The slider below it also changes the value, up to 10 mm; type larger values in the field
- Horizontal gap: blank space between neighboring dots, lines, triangles, hexagons or diamonds (with a diameter of 5 mm and a gap of 5 mm, the dots are 5 mm apart). They touch at 0, which gives a solid fill for lines and hexagons. Grid lines and the weave use it in both directions. Waves and zigzags also grow with the width and gap. Only dots also use the vertical gap. The checkerboard and gingham do not use it
- The honeycomb draws a mesh of hexagons with lines: Width is the line width, and the gap is the space between facing lines. Size jitter, Density, Reshuffle and Remove Shapes Cut by the Edge do not apply to it
- Same as width (diameter / side): keeps both gaps equal to the size of the shapes. The gap fields cannot be edited while it is on. Not used for the checkerboard and gingham
- Vertical gap: blank space between dots above and below. With Link on, it equals the horizontal gap. In the hexagonal layout, equal values give the same gap in every direction
- Fit to edges: adjusts the pattern slightly so that it ends evenly at all four edges (inside the margin, if any). Not available for slanted patterns (diagonal lines, or angles that are not multiples of 90°) or random dots
  - Half: lines, dots, squares, triangles, hexagons or diamonds are cut in half at the edges (their centers fall on the edges). For grid lines, the cells at the edges are cut in half
  - Whole (default): they touch the edges without being cut. For the gingham, the edges fall in the middle of the blank squares, so every side looks the same. For waves and zigzags, the top and bottom edges fall midway between two lines
  - Lines, dots, triangles, hexagons and diamonds keep their shape and size; only the gap changes (for lines with Same as width on, the width changes too, so that both stay equal). Waves and zigzags keep their width, while the wave size and gap change so that the left and right edges meet a crest or trough. Grid lines and the honeycomb keep their width, and their cells stay as square or as regular as possible
  - The checkerboard and gingham, and triangles, hexagons and diamonds with no gap, leave no space to adjust, so their count and size change to keep their proportions as close as possible to the original. Herringbone and the Japanese patterns are adjusted in the same way, without changing the line width
  - Half, and any fit of the gingham, ignores Remove Shapes Cut by the Edge
- Remove Shapes Cut by the Edge: when on (default), only the dots, checkerboard and gingham squares, triangles, hexagons or diamonds that fit completely inside the object's shape (inside the margin, if any) are placed. When off, those crossing the edge are kept and cropped by the shape. Not used for lines or library and document patterns
- Color: a solid swatch of the document. The default is black. Global and spot colors stay linked to their swatches. The light squares of the gingham are 50% of this color. In the weave, the holes between the threads get this color and the threads lighter tones of it (the background is hidden). Grouped swatches are listed under the name of their group
- Background: sets the fill of the objects to the chosen swatch. It covers the whole object, including the margin. Leave As Is (default) keeps the current fill, and None removes it
- Make Shapes of Transparent Parts: turns each gap or cell enclosed by lines into its own filled shape behind the pattern. The color is the one chosen in Background, or 20% of the pattern color when none is chosen. While it is on, the fill of the object is left alone (None in Background still removes it). Available for the basic and Japanese patterns. Patterns without transparent parts, such as the weave, get nothing

#### Dot Settings (when a dot pattern is selected)

- Layout: Grid, Staggered, Brick by Row, Brick by Column, Hexagon or Random. It is linked with the selected sample, so you can choose in either place. Staggered, Brick by Row and Brick by Column have no sample and are available only here. The layout carries over when you switch the source to Symbols (in Document)
- Gradient: changes the dot size gradually from 0% to 100% across the object (100% is the given diameter), toward the right, left, bottom or top. With a margin, it runs across the area inside it. The dots stay in place. Not used for symbols
- Size jitter: varies the dot size. Dots shrink from the given diameter by up to this percentage (0-90%)
- Density: share of the randomly placed dots to keep. Used only by Dots (Random)
- Reshuffle: draws a new random arrangement and size jitter

#### Confetti Settings (when the confetti is selected)

Scatters short strips of equal length (5 times the width) at random angles, kept at least the gap apart and spaced as evenly as possible. Fit to edges and Angle are not used. Shown in the same place as Dot Settings.

- Shape: Confetti, Confetti (Detailed) or Confetti (Round Caps). Detailed uses shorter strips (2.5 times the width) and places about 1.6 times as many in the same area, with the same width and gap. Round Caps rounds both ends of the strips, which are as long as those of Confetti, rounded ends included. They share one sample, which changes to the chosen shape. Option-clicking the sample also switches it
- Size jitter: varies the length of the strips. They get shorter by up to this percentage (0-90%), never shorter than their width; the width stays the same
- Density: share of the strips to keep
- Reshuffle: draws a new scatter

#### Line Settings (horizontal or vertical lines) and Diagonal Line Settings (diagonal lines)

Shown in the same place as Dot Settings.

- Gradient: changes the line width gradually from 0% to 100% across the object (100% is the given width). Across the lines, each line gets its own width; along the lines, each one becomes a wedge. The lines are made as filled paths
- Direction (diagonal lines only): rising or falling. They share one sample, which changes to the chosen direction. Option-clicking the sample also switches it

#### Japanese Patterns (when the source is Japanese Patterns)

- This category follows Basic Patterns in the source menu and has 44 patterns
  - seigaiha, fish scales, shippo, shippo (filled), asanoha, kikko, tsumiki, bishamon kikko, kagome, sayagata, raimon, ajiro, higaki, sankuzushi, hishi, irekobishi, waribishi, matsukawabishi, nami, tatewaku, fundo, fundo (filled), juji, kanoko, houndstooth, uroko, kazaguruma, yagasuri, samekomon (shark skin), amime (fishing net), kikko (filled), komochi kikko, tsumiki (striped), kagome (lines), kagome (double lines), koji, higaki (lines), kuginuki, umebachi, sakura, kiku, kikko (with flowers), kumi kikko and tomoe
- Size, gap, color, background, angle, margin, Fit to edges and Convert work as they do for the basic patterns
- Width is the width of the lines or strips, and Gap the space between them. The size of the repeat follows from both
- Fish scales take a Width instead of a thickness; the gap is the space between the scales
- Samekomon is set by the diameter of its dots and the gap between them
- Shippo (filled), kikko (filled), fundo (filled), kuginuki, houndstooth, uroko, kazaguruma, yagasuri, umebachi, sakura, kiku and tomoe are sized by the width of a unit and do not use the gap
- Shippo (filled) has two tones: petals in one direction use 50% of the selected color

#### Wave Settings (when wavy lines, zigzag or concentric circles are selected)

Shown in the same place as Dot Settings.

- Shape: wavy lines, zigzag or concentric circles. Concentric circles spread from the center of the object. Fit to edges adjusts their gap to the shorter side (the outside of a circle meets the edge with Whole, the middle of its line with Half). Angle and pattern swatches are not available for them. Seigaiha places rows of triple circles, each partly hidden by those in front; Width is the line width and the gap the space between lines (a circle is 6 times their sum across). They share one sample, which changes to the chosen shape. Option-clicking the sample also switches it

#### Grid Settings (when the grid lines are selected)

Shown in the same place as Dot Settings.

- Shape: Grid Lines or Grid Lines (Open Corners). Open Corners stops the lines short of each crossing (not when the gap is 0). They share one sample, which changes to the chosen shape. Option-clicking the sample also switches it

#### Gingham Settings (when the gingham, weave or herringbone is selected)

Shown in the same place as Dot Settings.

- Shape: gingham, weave or herringbone. Weave is a plain weave whose threads alternate over and under; Width is the width of a thread, and Horizontal gap the space between threads. Herringbone splits 45-degree lines into columns that alternate in direction. They share one sample, which changes to the chosen shape. Option-clicking the sample also switches it

#### Polygon Settings (when a polygon is selected)

Shown in the same place as Dot Settings.

- Shape: honeycomb, triangles, hexagons or diamonds. They share one sample, which changes to the chosen shape. Option-clicking the sample switches to the next shape
- Size jitter: varies the size of the polygons. They shrink from the given size by up to this percentage (0-90%)
- Density: share of the polygons to keep. The rest are removed at random without changing the arrangement
- Reshuffle: draws new sizes and a new choice of polygons to remove

#### Symbol Settings and Layout Settings (when the source is Symbols (in Document))

Basic Pattern Settings and Dot Settings change for symbols.

- Size: length of the symbol's longer side
- Horizontal gap, Vertical gap, Fit to edges, Remove Shapes Cut by the Edge and Background: same as for dots. The gaps and Fit to edges use Size in both directions, so narrow symbols get more space along their shorter side
- Layout: Grid, Staggered, Brick by Row, Brick by Column, Hexagon or Random, arranged like the dots of the same names
- Size jitter, Density and Reshuffle: same as for dots
- Color, Scale and Swatch are not used

#### Options

- Scale: scales only the pattern (1-1000%). The menu beside it offers 25%, 50%, 100%, 150% and 200%. Not used for the basic patterns, the Japanese patterns or symbols
- Angle: rotates only the pattern. The menu beside it offers 45°, 90° and 180°. For diagonal lines it is added to their 45 degrees. Not used by Dots (Random). Symbols rotate together with their arrangement (in the Random layout, only the symbols rotate)
- Margin: space between the object's edge and the pattern. The pattern fills the shape moved inward by this width, following ellipses and rounded corners too. A negative value moves the shape outward, so the pattern extends beyond the object; it is then always applied to a copy
- Pattern: how the pattern is converted. Choose one of the following
  - None: leaves separate shapes and lines as they are placed, and library patterns as pattern fills
  - Expand (default): converts the pattern to regular paths. You can edit each shape, but it is no longer a pattern fill or strokes
    - Pathfinder Crop cuts off everything outside the object's shape, so there is no clipping mask, and the paths of the gingham do not overlap
    - For symbols, breaks the links and leaves the objects inside. Those crossing the edge get a clipping mask instead of Crop, which would remove strokes
  - Swatch: instead of placing separate shapes, adds one repeat to the swatches as a pattern and fills a path in the object's shape with it. Shapes from Make Shapes of Transparent Parts stay out of the swatch, as separate shapes behind it
    - Available for dots (except random, and with no size jitter or gradient), lines (with no gradient), waves, zigzags, grid lines, the weave, herringbone, the honeycomb, the checkerboard, the gingham and all Japanese patterns
    - While another pattern is selected, the choice switches to None
    - Fit to edges, Angle and Margin work the same as with separate shapes
    - Shapes crossing the edge are cut there. Remove Shapes Cut by the Edge is not used
    - The swatch is named after the pattern, size and gap, for example "Dots (Grid) 3mm-3mm" (the adjusted values when fitted to the edges)
- Apply to: the object that receives the pattern
  - Original (default): pattern fills replace the fill of the object itself (Background is then not available). For separate shapes and lines, or with a margin, the object becomes a clipping mask with the pattern inside. Its fill stays behind the pattern and its stroke in front. A pattern made earlier with this script is removed and replaced
  - Copy: keeps the object, places the pattern in the same shape directly in front of it, and groups them. An earlier pattern is kept, and the new one goes in front of it, for example lines over dots
  - Expand and negative margins always use a copy. Whether the earlier pattern is replaced or kept follows the choice made before the option was dimmed
- Backdrop (below the preview): white (default), gray or black, for checking white patterns and light colors. The samples get the same backdrop. It does not affect the pattern that is made
- Reset (button at the lower left): returns every setting to its default, except the source and the selected pattern

### Notes

- How the pattern is built depends on its kind
  - Dots, squares and so on: one regular path per shape. When shapes crossing the edge are kept, a clipping mask in the object's shape crops them (with Expand, the paths themselves are cropped)
  - Symbols: symbol instances, so editing the symbol later changes them all. When those crossing the edge are kept, a clipping mask crops them
  - Lines: stroked paths, cropped by a clipping mask
  - Basic patterns with Swatch: a path in the object's shape (moved inward by the Margin), filled with the new pattern
  - Library and document patterns: a path in the object's shape (moved inward by the Margin), filled with the pattern. The pattern is added to the document's swatches
- With Fit to edges, the gap depends on the object's size, so one swatch is added for each size. Running the script again with the same pattern adds none. Swatches of replaced patterns remain.
- Pattern fills (basic patterns with Swatch, and library or document patterns with None) get a Transform effect at 100% with only Transform Patterns on. Running the script again on the same object does not add another, and keeps the values you changed. Click Transform in the Appearance panel to change the size, angle or position of the pattern later. The object itself does not change.
- When only the object is moved, a pattern fill may shift inside it. Turn on Transform Patterns when moving, or run the script again. Moving the ruler origin also shifts it.
- On screen or in PDF viewers, a pattern swatch may show hairlines where its tiles meet, or look slightly shifted (lines, tightly spaced dots and the gingham). If that matters, choose None.
- Works on paths and compound paths. Text, images, lines, clipping paths, guides and locked or hidden objects are skipped. Create outlines before filling text.
- With nothing selected, a rectangle the size of the current artboard (no fill or stroke) is made at the back of the current layer and filled. This does not work while the current layer is locked or hidden. To reach into the bleed, set a negative Margin.
- When a group is selected, each path inside it is filled.
- A sample shows an area of about 42 mm square at 100%. It does not reflect the scale and angle. Samples of lines, the weave, herringbone, the Japanese patterns, triangles, hexagons and diamonds (size-to-gap ratio and color) and the checkerboard and gingham (color only) are schematic. The confetti sample reflects only size jitter, density and color. Samples of dots reflect every setting except the margin and overflow. Samples of symbols show only the symbol and the background.
- Library samples are made the first time you choose the library and kept in `~/Library/Application Support/AiPatternFill/samples`, so they appear at once from then on.
- With several objects selected, the preview shows the shape of the first one.
- When the pattern is too fine to see as a whole, the preview enlarges the center. Exact positions (or the arrangement, for random) may then differ from the result.
- Whether a symbol is cut by the edge is judged by the rectangle around it. Its size includes strokes and anything hidden by clipping masks inside the symbol.
- The preview of symbols reflects the angle of the arrangement but does not rotate the symbols themselves.
- Symbols (in Document) lists only those of the current document. Occasionally Illustrator does not return the name of a symbol, and that symbol is left out of the list. Reopening the document brings it back.
- For patterns from libraries and documents, the preview scales an image made when the source was loaded. It ignores the angle, and the pattern may start at a different position. Click Update to render the preview exactly as the result (the dialog closes and reopens).
- When shapes cut by the edge are removed, the rest are arranged around the object's center so that as many as possible fit (above 10,000 shapes, one is simply placed at the center).
- The limit is about 50,000 dots, filled squares, triangles, hexagons or diamonds per object (10,000 for random dots, confetti and symbols). Symbols take longer as their number grows; several thousand can take tens of seconds.
- Changing the object's shape or size afterwards does not change the pattern. Run the script again.
- With Expand, the gradient areas of patterns with gradients become 300 ppi images. Images cannot be cropped, so a clipping mask is used in that case.
- With Apply to set to Original, the object's own appearance (multiple fills or strokes, effects) may be lost.
- Samples are made for up to 300 patterns. For the rest, hover over or click a cell to see the name.
- Working documents and libraries open briefly during processing and close without being saved.
- Undoing the result may take several steps.
- Tested with Illustrator 2027.

### Article

[Fill objects with a pattern without cutting it at the edges, with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/nf6dbfad58aa1)

### Update History

- v1.22.0 (2027-01-02) Added Make Shapes of Transparent Parts: in the basic and Japanese patterns, each gap or enclosed cell becomes its own filled shape, in the Background color, or in 20% of the pattern color when none is chosen. With Swatch, these shapes stay out of the pattern. Grid Lines (2) is gone, since Grid Lines with this option makes the same thing. Tightened the rows in the right column so that the dialog keeps its size
- v1.21.0 (2027-01-02) Added Grid Lines (2) to the basic patterns: besides the lines, it fills the cells with a light tone, as paths separate from the lines. Choose it in Shape for the grid, or Option-click the sample
- v1.20.0 (2027-01-02) Added three Japanese patterns, for a total of 44: kikko (with flowers), kumi kikko and tomoe
- v1.19.0 (2027-01-02) Added 13 Japanese patterns, for a total of 41: samekomon (shark skin), amime (fishing net), kikko (filled), komochi kikko, tsumiki (striped), kagome (lines), kagome (double lines), koji, higaki (lines), kuginuki, umebachi, sakura and kiku. The Japanese dialog now shows how to read their names
- v1.18.0 (2027-01-02) Moved Fish Scales from the basic patterns (Shape for polygons) to Japanese Patterns, where it can also be made into a pattern swatch; Jitter, Density and Remove Shapes Cut by the Edge no longer apply to it. Sped up the preview when switching patterns, above all for fish scales, waves, zigzags, concentric circles, gingham, triangles, hexagons, honeycomb, diamonds, checkerboard, weave and open grids. Changing the color or the background no longer recalculates the shapes
- v1.17.1 (2027-01-02) Renamed Symbols in the source menu to Symbols (in Document) and moved it above Open Documents
- v1.17.0 (2027-01-02) Added a Japanese Patterns category to the source menu, with 27 patterns: seigaiha, shippo, shippo (filled), asanoha, kikko, tsumiki, bishamon kikko, kagome, sayagata, raimon, ajiro, higaki, sankuzushi, hishi, irekobishi, waribishi, matsukawabishi, nami, tatewaku, fundo, fundo (filled), juji, kanoko, houndstooth, uroko, kazaguruma and yagasuri. Seigaiha and Ajiro moved there from Shape in the basic patterns. Added a menu beside Scale that offers 25%, 50%, 100%, 150% and 200%
- v1.16.0 (2027-01-02) Added Seigaiha (rows of overlapping triple circles, in Shape for the waves), Ajiro (interlocking strips) and Herringbone (diagonal lines that change direction in every column, both in Shape for the gingham), and Fish Scales (in Shape for the polygons). Option-clicking the sample also switches to them
- v1.15.0 (2027-01-02) Added Concentric Circles to Shape for the waves (circles spreading from the center of the object). Option-clicking the sample also switches to it
- v1.14.0 (2027-01-02) Added Confetti (Round Caps), whose strips have rounded ends. Choose it in Shape for the confetti, or by Option-clicking the sample
- v1.13.0 (2027-01-02) With nothing selected, the current artboard is filled (a rectangle of the same size is made at the back of the current layer)
- v1.12.0 (2027-01-02) Added Weave, a plain weave whose threads alternate over and under. Choose it in Shape for the gingham, or by Option-clicking the sample
- v1.11.4 (2027-01-02) Renamed the dialog box to "Pattern Maker"
- v1.11.3 (2027-01-02) Fixed the polygon sample not changing to Honeycomb when an earlier Shape choice was saved
- v1.11.2 (2027-01-02) Restored the Dots (Hexagon) sample. The polygon sample is now Honeycomb by default; choose triangles, hexagons or diamonds in Shape or by Option-clicking the sample
- v1.11.1 (2027-01-02) Made the dialog faster: samples are computed again only when a related value changes, and confetti is computed faster. The confetti sample no longer reflects the width-to-gap ratio
- v1.11.0 (2027-01-02) Confetti is now scattered more evenly. Added Confetti (Detailed), which uses shorter strips and more of them with the same width and gap; choose it in Shape or by Option-clicking the sample. The Dots (Hexagon) sample is replaced by Honeycomb, formerly Hexagons (Honeycomb) in the polygon Shape menu; choose Dots (Hexagon) in Layout
- v1.10.0 (2027-01-02) Added Gradient for dots and for horizontal, vertical and diagonal lines, which changes the dot size or the line width from 0% to 100% across the object in one of four directions. Added Confetti to the basic patterns, which scatters short strips at random angles; Size jitter varies their length. Added Hexagons (Honeycomb) to the polygons, a mesh of hexagons drawn with lines. Removed Dots (Brick by Column) from the pattern samples; choose it in Layout. Pattern is now set to Expand by default. The menu beside Angle is now only as wide as its arrow and attached to the field. Half in Fit to edges now cuts the cells at the edges of grid lines in half. Removed Octagons from the polygons. Pattern fills now get a Transform effect (100%, patterns only), so they can be adjusted later
- v1.9.0 (2027-01-02) Added a slider below Diameter (Width, Side) in the basic pattern settings. Removed Dots (Staggered) and Dots (Brick by Row) from the pattern samples; choose them in Layout. Added Grid Lines, Grid Lines (Open Corners), Wavy Lines, Zigzag and Diamonds to the basic patterns. Triangles, hexagons, octagons and diamonds now share one sample and are chosen in Shape. Rising and falling diagonal lines share one sample, chosen in Direction, while wavy lines and zigzag, and the two kinds of grid lines, each share one chosen in Shape. Option-clicking a shared sample also switches it. Removed Replace Existing Pattern: Original now replaces an earlier pattern, and Copy adds to it. Moved Apply to to Options, and its default is now Original. Size jitter, Density and Reshuffle now also work for polygons. Samples are now grouped by kind, one kind per row, and larger (3 rows of 4). Added a menu with 45°, 90° and 180° beside Angle
- v1.8.2 (2027-01-01) Fixed symbol samples that sometimes showed parts of other symbols
- v1.8.1 (2027-01-01) The Expand Pattern and Make a Pattern Swatch checkboxes are now the Pattern radio buttons (None, Expand, Swatch), moved from Finishing to Options. The Finishing panel is now called Target. Preview backdrop is now called Backdrop and sits on the same row as Update
- v1.8.0 (2027-01-01) Layout in Dot Settings now also works for the basic dot patterns and is linked with the selected sample. Preview backdrop now also applies to the pattern samples
- v1.7.0 (2027-01-01) Added Preview backdrop, which sets the color behind the preview to white, gray or black. The "Pattern" line below the samples now reads "Selected pattern"
- v1.6.0 (2027-01-01) Added Symbols as a source, which arranges a symbol of the document in a grid, staggered, brick, hexagon or random layout. Margin now accepts negative values and replaces Offset for dots
- v1.5.1 (2027-01-01) The status text below the preview is now blank when the whole object is shown. Make a Pattern Swatch is now dimmed while Expand Pattern is on. Moved Remove Shapes Cut by the Edge below Fit to edges in the basic pattern settings. Apply to now fits on one row, and "Copy (keep original)" is now "Copy"
- v1.5.0 (2027-01-01) The Color and Background menus now list grouped swatches under the name of their swatch group
- v1.4.1 (2027-01-01) Widened the space between the Source menu and the pattern count. Widened the Color and Background menus. Moved the options from Remove Shapes Cut by the Edge down into a new Finishing panel
- v1.4.0 (2027-01-01) Shows the number of patterns in the chosen source next to the Source menu. Made the right column of the dialog more compact and moved Reshuffle next to Size jitter
- v1.3.3 (2027-01-01) Fixed extra blank space below the title of the Pattern panel. Widened the gap above the preview. The "center only" preview status now reads "center, enlarged"
- v1.3.2 (2027-01-01) In the Source dropdown menu, the classic libraries now come after the other libraries, grouped under a Classic heading. Fixed the dialog sometimes reopening instead of closing when you click Cancel
- v1.3.1 (2027-01-01) The dropdown menus now show a thin rule between groups instead of a blank row
- v1.3.0 (2027-01-01) Added octagons to the basic patterns. Fit to edges now keeps the proportions of squares, triangles and hexagons as close as possible to the original
- v1.2.2 (2027-01-01) Unified the wording for "pattern" in the Japanese dialog (no change to the English dialog)
- v1.2.1 (2027-01-01) Fixed occasional failures with "an Illustrator error occurred: 1346458189 ('MRAP')" or "Target layer cannot be modified" (the script now retries). Fixed zero-width paths left along the edge by Expand Pattern
- v1.2.0 (2027-01-01) Added Apply to (Original / Copy). Expand Pattern now cuts off overflow and overlaps, and works with every basic pattern
- v1.1.1 (2027-01-01) Fixed hairlines that could appear in PDF viewers in dots and the checkerboard made into a pattern swatch
- v1.1.0 (2026-12-31) Added Make a Pattern Swatch for evenly spaced dots, lines, the checkerboard and the gingham
- v1.0.0 (2026-12-31) First release
