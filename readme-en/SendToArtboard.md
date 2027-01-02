# Duplicate or move selected objects to another artboard

[![Direct](https://img.shields.io/badge/Direct%20Link-SendToArtboard.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/artboard/SendToArtboard.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SendToArtboard.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Duplicates or moves the selected objects to the same position on the next, previous or specified artboards, all other artboards, or a new one.

### Main Features

- Choose Move or Duplicate in the dialog box
- All sends every object on the active artboard
- Choose Existing artboard or New artboard as the destination, then the detail below it
  - Existing artboard: Next, Previous, All others or Specified
  - New artboard: Last, Right or Below
- Click an artboard in the map to choose it as the destination. Shift-click to choose several
- All others duplicates the objects to every artboard other than their own
- New artboards are the same size as the one the objects are on
  - Last continues the layout, following its direction, spacing and column count
  - Right creates it to the right of the artboard the objects are on. If there is no room, the artboards on the right move over together with their artwork
  - Below creates it directly below the artboard the objects are on, aligned to its left edge. If there is no room, the artboards below move down together with their artwork
- Shows the artboard layout in the dialog box, with the destination artboards framed in red (and the positions of the objects to send). An artboard that is about to be created is filled with gray
- Show red frames on canvas also frames the destination artboards in red on the canvas (on by default). The frames go away when the dialog box closes
- Move or Duplicate, the destination, the artboard reference point and the canvas frames setting are remembered (the number of the specified artboard is not)
- Choose with Artboard Reference Point which of nine points on the artboard the position is measured from (top left by default), so a page number at the bottom right, for example, stays in place on artboards of other sizes
- Choose Move or Duplicate, the destination and more with the keyboard
- When objects on several artboards are selected, each goes to the artboard after (or before) its own
- The duplicated or moved objects are selected afterward, so running the script again continues to the following (or preceding) artboard

### How to Use

1. Select the objects (with nothing selected, everything on the active artboard is sent)
2. Run the script and choose the options under Objects and Destination
3. Check the destination framed in red and click OK

### Options

These keys choose each option.

| Key | Item |
|---|---|
| M / D | Move / Duplicate |
| E | All |
| N / P | Existing artboard: Next / Previous |
| S | Existing artboard: Specified |
| A | Existing artboard: All others |
| W | New artboard: Last |
| R / B | New artboard: Right / Below |
| F | Show red frames on canvas |

### Notes

- All leaves out locked and hidden objects and guides. An object that spans several artboards belongs to the one its center is on. This setting is not remembered
- "Next" and "Previous" follow the order in the Artboards panel
- Objects with no destination (next from the last artboard, previous from the first) are left as they are; the script does not wrap around
- When sending to several artboards, Move is not available, and the current artboard stays the same afterward
- Objects already on the specified artboard are left as they are
- When sending to a new artboard, objects selected on several artboards all go to one new artboard, sized after the artboard of the first (frontmost) selected object, which is also the base for Right and Below
- An artboard created with Right or Below comes right after the one the objects are on in the Artboards panel
- When Right or Below moves other artboards, locked and hidden objects also move with their artboard. Objects outside every artboard stay where they are
- For a new artboard, the red frame on the canvas shows where it will be created. When other artboards have to move, the frame may overlap them before they do
- A new artboard that does not fit on the canvas cannot be chosen. Last goes to the right of or below all artboards when it does not fit in the layout
- With a single artboard, change the gap (20 pt by default) with `NEW_ARTBOARD_GAP` at the top of the script
- Objects outside every artboard are treated as being on the current artboard
- Each copy goes on the same layer as its original, directly in front of it

### Article

[Duplicate or move the selected objects to the same position on another artboard with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/n82696afa0acd)

### Update History

- v1.7.0 (2027-01-03): Added Show red frames on canvas, which also frames the destination artboards on the canvas
- v1.6.1 (2027-01-02): Right and Below now place the new artboard next to the artboard the objects are on, not the active one
- v1.6.0 (2027-01-02): The new artboard can now be placed with Last, Right or Below (New artboard (after active) is gone). Destinations are now split into Existing artboard and New artboard, with the details below each. The Artboard Reference Point panel is now only as wide as it needs to be. Renamed Action to Objects, and All objects to All
- v1.5.2 (2027-01-02): Shortened the Japanese label of Artboard Reference Point (no change in English)
- v1.5.1 (2027-01-02): Shortened Everything on artboard to All objects
- v1.5.0 (2027-01-02): Added Everything on artboard, which sends every object on the active artboard; the script now also runs with nothing selected. Move now comes before Duplicate. A new artboard is filled with gray in the layout
- v1.4.1 (2027-01-02): Renamed New artboard (after the active artboard) to New artboard (after active)
- v1.4.0 (2027-01-02): Split New artboard into New artboard (last) and New artboard (after the active artboard). New artboards now follow the direction, spacing and column count of the current layout
- v1.3.1 (2027-01-02): Renamed Position Measured From to Artboard Reference Point
- v1.3.0 (2027-01-02): Destinations can be chosen by clicking the map (Shift-click for several). Added the reference point and keyboard selection. Renamed All artboards to All other artboards. Duplicate and Move are stacked vertically again
- v1.2.0 (2027-01-02): Added All artboards as a destination
- v1.1.0 (2027-01-02): Added Previous artboard, Specified artboard and New artboard as destinations. The dialog box now shows the artboard layout with the destinations framed in red. Duplicate and Move now sit side by side. Renamed the file from DuplicateToNextArtboard to SendToArtboard
- v1.0.0 (2027-01-02): Initial version
