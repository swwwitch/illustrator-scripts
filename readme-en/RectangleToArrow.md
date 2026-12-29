# Turn rectangles into arrows

[![Direct](https://img.shields.io/badge/Direct%20Link-RectangleToArrow.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/stroke-table/RectangleToArrow.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RectangleToArrow.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Turns each selected rectangle or rule into an arrow that fills its bounds. Rotated rectangles and slanted rules work too.
- Choose Fill, Pentagon, Stroke (Butt Cap) or Stroke (Round Cap), and adjust the thickness, height and angle with a live preview.
- Reverse the direction or make a double-headed arrow with the icons, or by modifier-clicking a type button.

<img alt="The Rectangle to Arrow dialog" src="../png/ss-430-802-144-20261012-011629-s.png" width="50%" />

### Features

#### Type

- Pick the type with four stacked buttons that show the arrow shape. The selected one has a gray background and a darker frame
  - Fill: a single closed path. Set the tip angle with Angle. The original path is rewritten, so its effects and stacking order stay
  - Pentagon: points one end of the rectangle across its full short side. Set the tip angle with Angle. Like Fill, it rewrites the original path
  - Stroke (Butt Cap): a straight shaft and a chevron head stroked with butt caps and miter joins
  - Stroke (Round Cap): the same with round caps and round joins
- The Up and Down arrow keys also switch the type. No number field has focus right after opening, so they work straight away; once you click a number field, they step that field instead
- The two stroke types apply the Outline Stroke effect to each line, group the lines, and apply the Pathfinder (Add) effect to the group. They stay live, so you can still edit the stroke weight and so on
- Direction: the arrow runs along the long side (or the rule itself), pointing right when mostly horizontal and up when mostly vertical. Unrotated wide rectangles point right, tall ones up. Squares follow the more horizontal side and point up-right at 45°
  - For squares, choose Horizontal or Vertical under Direction (Horizontal by default; Vertical points up). Rectangles and rules are unaffected, and the option is dimmed when no square is selected
  - Option-click (Alt-click) a button to reverse the direction. Do it again to switch back
  - Command-Option-click (Ctrl-Alt-click) a button to toggle a double-headed arrow
  - The link (double-headed) and ⇄ (reverse) icons under the type buttons switch them too. Reverse is unavailable for double-headed arrows
  - Direction and double-headed apply to all four types. The button drawings follow the current direction

#### Thickness

- Fill: the shaft thickness as a percentage of the rectangle's short side (1–100%, starting at 45%)
- Stroke types: the stroke weight in the Stroke units set in Preferences. It starts at 15% of the first target's short side, converted to those units (or the rule's own stroke weight when the first target is a rule)
- Switching types also switches the field between % and the stroke units. Each type keeps its own value when you switch
- Use the ∧∨ buttons or the ↑↓ keys (Shift for the next multiple of 10, Option for 0.1 steps)
- Not used for Pentagon (the field is dimmed)

#### Height

- The arrow height (head width) as a percentage of the rectangle's short side (1–500%, starting at 100%). Shared by the fill and stroke types; not used for Pentagon
- The shaft thickness and stroke weight do not change. On filled arrows, the shaft is capped at the height when the height is smaller
- The head length follows the height, keeping the Angle (fill) or a right angle (stroke)

#### Angle

- The tip angle of the filled arrowhead and the pentagon, measured between the axis and a slanted side (1–89°, starting at 45°). 45° gives a right-angled tip; smaller values make it sharper. Shared by Fill and Pentagon; not used for the stroke types
- When the rectangle is too short for the angle, the point is capped at the full length (single) or half the length (both ends), so the tip gets blunter

#### White Outline

- Turned on in the White Outline panel, it places a white copy behind the arrow and turns it into a white outline with the Offset Path effect (off by default). Works with all four types
- Offset: the outline width (the Offset Path amount) in ruler units. Starts at half the stroke width for the stroke types, or 1/10 of the first target's short side for Fill and Pentagon
- For the stroke types, Offset follows half the stroke width when you change Thickness
- Joins: Miter or Round, as stacked radio buttons. Picking a type switches it to Round for Stroke (Round Cap) and Miter for the others
- For Fill and Pentagon, the white copy gets the Add and Offset Path effects. The arrow and the outline are grouped, and the group gets the Divide effect, so expanding it splits the outline from the arrow without overlap
- For the stroke types, turning it on also turns on Expand Appearance (Expand Appearance stays on while White Outline is on). The expanded path is copied in white, placed behind, and given the Offset Path effect. The arrow and the outline are grouped
- The outline is a copy, so it does not follow later edits to the arrow

#### Tip adjustment (follows Expand Appearance)

- For the stroke types, when Expand Appearance is on (including when White Outline turns it on), the shaft is pulled back from the arrowhead by 1/10 of the stroke width; double-headed arrows are trimmed at both ends. When it is off, the shaft is not shortened. There is no checkbox for it
- Because the shaft end no longer overlaps the head's stroke, Expand Appearance leaves fewer stray anchor points

#### Expand Appearance

- For the stroke types, expands the appearance on OK, leaving a single path with no effects (off by default). Not shown in the preview
- After expanding, curved parts (round caps and joins) are rebuilt as arcs of 90° or less to reduce anchor points

#### Rules

- Besides rectangles, straight open paths (two points) are converted too. Since their short side is 0, a quarter of the line's length is used as the short side. Slanted lines get an arrow along the line
- When the first target is a rule, the dialog opens with Stroke (Butt Cap) selected

#### Shape and color

- The head is right-angled and half the height long. On short rectangles it is capped at the full length (single) or half the length (double-headed)
- Stroked arrows pull the path inward by the stroke weight so that the caps and the pointed tip stay within the rectangle. The thicker the stroke, the smaller the head
- The color comes from the rectangle's fill. When the fill is none or white, the stroke color is used; with neither fill nor stroke, black

#### Preview

- The preview is always on, from the moment the dialog opens. Copies are turned into arrows while the original rectangles are hidden; Cancel restores them

### How to use

1. Select the rectangles or rules to turn into arrows (items inside groups count; several at once is fine)
2. Run the script and set the type, thickness, height and angle in the dialog (only the angle for Pentagon, no angle for the stroke types)
3. Click OK to replace them

### Notes

- Only rectangles (four points without handles and four right angles, rotated or not) and rules (two-point open paths without handles, slanted or not) are converted. Rounded rectangles, parallelograms, curves, and locked or hidden items are skipped
- Stroked arrows do not keep effects that were on the original rectangle
- Stroked arrows use the same stroke weight for every rectangle (the filled shaft is a percentage of each rectangle's short side)
- Stroked arrows apply their effects through menu commands on every preview update, so redrawing can slow down with many rectangles

### Article

https://note.com/dtp_tranist/n/n789072361c12

---

### Update History

- v1.7.6 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.7.5 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v1.7.4 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.7.3 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.7.2 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.7.1 (2026-10-18) The white outline Joins now follow the type (Round for Stroke (Round Cap), Miter otherwise). Reworked the cleanup after Expand Appearance: for round caps, the cap and join arcs are rebuilt around the original line vertices in pieces of 90° or less; butt caps are left as they are. Fixed caps that the cleanup could distort. Centered the double-headed and reverse icons in the Type panel. For the stroke types, the white outline Offset now follows half the Thickness. Joins are now Miter and Round radio buttons, stacked. Removed the Adjust Tips checkbox; the tip adjustment now applies only when Expand Appearance is on. Added an Outline button on the left of the button row (toggles Outline and Preview)
- v1.7.0 (2026-10-17) Added the White Outline panel (Offset and Joins). Fixed round caps that could come out notched after Expand Appearance. The Up and Down arrow keys now switch the type (right after opening, or when no number field has focus). Moved Direction to the bottom of the Type panel, and kept the buttons right-aligned. Cancel now restores the original selection. Fixed an error (expandFixCheckbox is undefined) that v1.6.0 raised when opening the dialog box
- v1.6.0 (2026-10-17) Renamed Adjust for Expand to Adjust Tips and added Expand Appearance (expands the appearance on OK and rebuilds curves as clean arcs) for the stroke types. The dialog box now has two columns with right-aligned buttons (a Type panel with the type buttons and direction toggles on the left; an Options panel with Direction, Thickness, Height, Angle, Adjust Tips and Expand Appearance on the right)
- v1.5.0 (2026-10-17) Added Adjust for Expand to the stroke types (pulls the shaft back from each head by 1/10 of the stroke width; on by default)
- v1.4.0 (2026-10-17) Fill arrows now take their head angle from Angle too (shared with Pentagon)
- v1.3.0 (2026-10-12) Added Direction (Horizontal / Vertical) so squares can become vertical arrows. Fixed the tip and head ends of stroked arrows (butt and round cap) sticking out of the rectangle by the stroke weight
- v1.2.2 (2026-10-12) Pentagon's Angle is now the angle between the axis and a slanted side instead of the full tip angle (a right-angled tip is now 45° instead of 90°). The shapes are unchanged
- v1.2.1 (2026-10-12) Fixed squares rotated 45° pointing different ways depending on their anchor order (they now point up-right). The Pentagon button drawing is now easier to tell apart from Fill
- v1.2.0 (2026-10-12) Added the Pentagon type, with its tip angle set by Angle. Rotated rectangles and slanted or vertical rules are now supported
- v1.1.1 (2026-10-11) For horizontal rules, the dialog now starts with the stroke (butt cap) type and keeps the rule's stroke weight. Fixed stroked arrows inheriting the rule's arrowheads and width profile, overlapping anchor points at extreme heights, and missed white fills. The default stroke width and step now suit the stroke unit. Switching between the two stroke types keeps the stroke width
- v1.1.0 (2026-10-10) Added Height. Horizontal rules are now supported. The stroke types now take the thickness as a stroke weight in the Stroke units from Preferences. Added double-headed and reverse icons. A white fill now also falls back to the stroke color
- v1.0.0 (2026-10-10) Initial release

### Script info

- Version: v1.7.1
- First release: 2026-10-10
- Last updated: 2026-10-18
