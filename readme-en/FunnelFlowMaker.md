# Make a funnel chart from numbers or a row of shapes

[![Direct](https://img.shields.io/badge/Direct%20Link-FunnelFlowMaker.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/shape/FunnelFlowMaker.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/FunnelFlowMaker.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Draws bars with lengths proportional to numbers and connects them with curved bands to make a funnel chart. The chart can run left to right or top to bottom, with percentages of the previous value.

It can also connect shapes you have already laid out, such as rectangles.

### Main Features

- Creates bars, bands, and labels from a list of numbers
- Left to right or top to bottom
- Percentages of the previous value between the shapes
- Connects shapes already laid out, regardless of stacking or selection order
- Fits the heights of those shapes (widths in a column) to the values
- Lower Ratio to make thin bars for small values easier to see
- Adjustable text sizes for values and percentages, curve strength, band color, and opacity
- Select a finished chart and run again to redraw the bands and percentages
- Preview; remembers the last settings
- Japanese and English UI

### What to Select

The script behaves differently depending on the selection.

| Selection | Result |
| --- | --- |
| A text with one number per line | Creates bars, bands, and labels below the text. The original text stays. |
| Number texts laid out one by one | Creates bars and bands at the positions of the numbers. The texts stay put and serve as the labels. |
| Nothing | Creates the chart at the center of the view from the numbers entered in the dialog. |
| Shapes in a row or a column | Connects the shapes with bands. The direction is detected automatically. |
| Shapes with number texts | Also adds percentages, and can fit the shapes to the values. |

### How to Use

1. Select one of the above.
2. Run `FunnelFlowMaker.jsx`.
3. Adjust the settings. The preview redraws whenever a setting changes.
4. Click Create.

### Bars Panel

Shown only when making bars from numbers.

| Item | Description |
| --- | --- |
| Numbers | One per line, from the first bar. A name such as "Visitors 53,928" also appears in the label. |
| Left to Right / Top to Bottom | Flow direction |
| Max Length | Length of the bar with the largest value; the others follow the values and Ratio. |
| Ratio | See "Adjusting the Ratio" below. |
| Thickness | Bar size along the flow: width for Left to Right, height for Top to Bottom |
| Gap | Gap between bars. Not used when fitting bars to laid-out numbers. |
| Color | Bar color |
| Add Value Labels | Placed above the bars for Left to Right, and to their left for Top to Bottom. |

### Bands Panel

| Item | Description |
| --- | --- |
| Curve | 0% draws straight edges; higher values draw smoother curves. |
| Single Color / Same as Previous Shape | How bands are colored. Same as Previous Shape uses the fill of the shape before each band (left or above), or the single color when it has no fill. |
| Color | The single color. Click the swatch to choose with the standard Color Picker. Grays become K-only in CMYK documents. |
| Opacity | Band opacity (%) |
| Add Percentages | Places each value's percentage of the previous value between the shapes, lined up with the values in the same font and color. |

### Text Size Panel

| Item | Description |
| --- | --- |
| Values | Size of the value labels. Starts from the size of the selected number text, if any. Not available when the selected texts themselves serve as the values. |
| Percentages | Size of the percentages. It scales with the value size. |

### Shape Heights (Shape Widths) Panel

Shown only when connecting shapes already laid out.

| Item | Description |
| --- | --- |
| Keep | Leaves the shapes as they are and only draws the bands. |
| Fit to Values | Resizes the other shapes (height in a row, width in a column) relative to the one with the largest value. Centers and stroke weights stay the same. Available only when every shape has a number. |
| Ratio | Used with Fit to Values. See "Adjusting the Ratio" below. |

### Adjusting the Ratio

When the values differ a lot, the bars for small values become very thin. Lowering Ratio evens out the differences so thin bars are easier to see. The longest bar and the order stay the same.

| Value | 100% | 70% | 50% |
| --- | --- | --- | --- |
| 53,928 | 100 | 100 | 100 |
| 44,458 | 82 | 87 | 91 |
| 11,846 | 22 | 35 | 47 |
| 1,379 | 2.6 | 7.7 | 16 |
| 795 | 1.5 | 5.2 | 12 |

(Length when the longest bar is 100)

Below 100%, bar lengths are no longer proportional to the values. When presenting the chart, add a note such as "Lengths are not proportional to the values." The percentages are always calculated from the actual values.

### Numbers That Can Be Read

Numbers such as "53,928", "795 users", and "1.2M" can be read. Percentages such as "82.4%" and lines with two or more numbers are not used. With laid-out shapes, each number text is assigned to the nearest shape.

### Settings Variables

Change these in User settings at the top of the script.

| Variable | Default | Description |
| --- | --- | --- |
| `DEFAULT_SETTINGS` | — | Initial dialog values (later runs use the last ones) |
| `CHART_GROUP_NAME` | `"Funnel Chart"` | Name of the group holding a chart made from numbers |
| `ALIGNED_THICKNESS_RATIO` | `0.67` | Initial bar thickness when fitting bars to laid-out numbers, as a ratio of their pitch |
| `GROUP_NAME` | `"Funnel Flow"` | Name of the group holding the bands and percentages. A selected group with this name is redrawn |
| `MIN_RATIO_PERCENT` | `10` | Lowest Ratio (%) |
| `BAND_TUCK_PT` | `1` | How far the band ends go under the shapes (pt), to avoid visible seams |
| `VALUE_UNITS` | 千, 万, 億, K, M | Units right after a number, with their multipliers |

### Notes

- Do not include background rectangles or bands made in other ways in the selection. They are treated as shapes to connect.
- Shapes inside groups are included. A clipping group is treated as one shape.
- No band is drawn where neighboring shapes touch or overlap.
- When laid-out numbers are close together, the percentages overlap them. Space the numbers out or turn off Add Percentages.
- Settings are saved to `illustrator-scripts/FunnelFlowMaker.json` in `Folder.userData`.

### Update History

- v1.0.1 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (2026-12-20) Initial version
