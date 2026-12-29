# Generate a long shadow from distance, angle and scale

[![Direct](https://img.shields.io/badge/Direct%20Link-LongShadowMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/LongShadowMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/LongShadowMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Generates a long shadow from the selected object using a distance, an angle and a scale. Adjust the values against a live preview and click OK to commit.

The shadow is built by bridging the original shape and a moved, scaled copy of it with faces. Its fill is the object's own fill with the saturation dialed down.

### Features

- Distance, angle and scale set from a number field and a slider (the stepper buttons (∧∨) and arrow keys step the value). Hold Shift while dragging the slider to step the angle by 15° and the scale by 10%
- Eight presets that set the scale and the angle in one go
- An offset that grows the shadow (miter, round or bevel corners)
- A Simplify pass that reduces the number of anchor points
- Average Edge, which trims the uneven far end of the shadow along a straight line
- Handles left on straight segments (lying at the same angle as the path) and collinear anchor points are removed automatically
- A preview built from stacked translucent copies
- Japanese and English UI

### Usage

1. Select a single object.
2. Run `LongShadowMaker.jsx`.
3. Set the distance, angle and scale. Picking a preset sets the scale and the angle together; the distance is left as it is.
4. Turn on Offset, Simplify and Average Edge if you need them.
5. Check the preview and click OK.

### Settings

| Setting | What it does | Default |
| --- | --- | --- |
| Distance | Length of the shadow, in points | Width plus height of the selection |
| Angle | Direction the shadow extends (-180° to 180°) | 45° |
| Scale | Size of the far end (1% to 300%); 100% matches the original | 100% |
| Offset | How much the generated shadow is grown, in points | Off (average of width and height divided by 20) |
| Join | Corner treatment used when growing the shadow | Round |
| Simplify | Reduces the anchor points in the shadow | On |
| Average Edge | Trims the uneven far end of the shadow along a horizontal or vertical line | Off |

### Notes

- Works on a closed PathItem, a CompoundPathItem, a GroupItem made only of closed paths, or a TextFrame.
- Groups and text are merged or outlined into a temporary shape first; the original object is left untouched.
- The offset is not shown in the preview. It is applied when you click OK.
- Average Edge is not shown in the preview either. A mostly vertical shadow (45° included) is cut along a horizontal line, a mostly horizontal one along a vertical line, at whichever end of the two side edges is nearer the original object.
- The `1% / 90°` preset actually runs at 0.01%, so that the shadow narrows to a point.
- Turning Simplify on opens Illustrator's Simplify dialog; that is an Illustrator limitation.
- The preview relies on Illustrator's undo. Mixing it with other operations can leave the history in an unexpected state.
- Original idea: [こじらせたクマー](https://note.com/nice_lotus120/n/nf406fb3ae2b4)

### Article

[【Illustrator】ロングシャドウをスクリプトで作成する｜DTP Transit 別館](https://note.com/dtp_tranist/n/n0be484dab7fc)

### Update History

- v1.7.4 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.3 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.7.2 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.1 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.0 (2026-11-09) Added Average Edge, which trims the uneven far end of the shadow along a horizontal or vertical line
- v1.6.1 (2026-11-09) Fixed the temporary outline (merged shape) used to build the shadow being left in the document for text and groups
- v1.6.0 (2026-11-09) Holding Shift while dragging a slider now steps the angle by 15° and the scale by 10%
- v1.5.0 (2026-11-09) After the handles along straight segments are removed, collinear anchor points are removed too; the look does not change
- v1.4.0 (2026-11-09) Handles lying at the same angle as the path (left on straight segments) are now removed from the generated shadow; the look does not change
- v1.3.9 (2026-11-09) Fixed the dialog failing to open with the error "buttonRow is undefined"
- v1.3.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.6 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.3.5 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.3.4 (2026-09-30): Fixed an error when running with characters selected by the Type tool
- v1.3.3 (2026-09-29): Dialog opacity changed to 98%
- v1.3.2 (2026-09-28): The button row is now built with the shared part. Target collection now uses the shared part
- v1.3.1 (2026-09-28): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.0 (2026-09-27): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.2.1 (2026-09-20): Added tooltips to the controls. Fixed the preview (nothing appeared for a group selection, an opaque copy was left behind for a text selection, copies survived closing the dialog by its close box) and the slider, preset and arrow-key values not staying in sync
- v1.2 (2026-02-25): First release
