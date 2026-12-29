# Apply a preset of preferences

[![Direct](https://img.shields.io/badge/Direct%20Link-PresetManager.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/preference/PresetManager.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/PresetManager.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- A utility that gathers the Illustrator preferences you actually touch often into a single dialog.
- Items that normally live in separate categories — General, Selection & Anchor Display, Type, Guides, Performance, File Handling and so on — can be changed in one place without switching tabs.
- The dialog opens with the current preferences loaded. Choosing [Default] or [Preset 1] from the dropdown fills the UI with a whole set of values.
- Nothing is written while you work; every change is saved at once when [OK] is pressed (pressing [Cancel] changes nothing).
- Two views are available: the sidebar view and the two-column view. The button at the lower left switches between them and carries your unsaved changes over; after a switch the dialog opens centered on the screen. The dialog first opens in the two-column view, then reopens in the view you used last.

#### Sidebar view

- Pick a category in the list on the left; its settings appear on the right.
- Each setting is listed in three columns: Setting | Default | Current. Default shows the value from the [Default] preset.
- Settings changed since the dialog opened get a "•" in front, the category name shows a count (for example "General (1)"), and the lower left shows the total.
- [Revert All Changes] reloads the preferences and discards every change.
- Clicking a setting name also toggles its checkbox.

#### Two-column view

- The classic single dialog with the category panels in two columns.

### Usage

1. Run the script; the dialog opens with the current preferences applied.
2. Change what you need. The button at the lower left switches between the sidebar and two-column views. Choosing [Default] or [Preset 1] from the dropdown loads a complete set of values into the UI (still not saved).
3. Press [OK] to save.

### Preferences covered

#### [General] category

| Item | Preference key |
| --- | --- |
| Show Rich Tool Tips | showRichToolTips |
| Show the Home Screen | Hello/ShowHomeScreenWS |
| Legacy "File > New" Interface | Hello/NewDoc |
| Show 'Print Bleed' generative AI buttons on Bleed | enablePrintBleedWidget |

The two middle labels are shortened to keep the dialog compact. The full wording used by Preferences ("Show the Home Screen When No Documents Are Open" and "Use Legacy \"File > New\" Interface") appears as a tooltip.

#### [Selection & Anchor Display] category

| Item | Preference key |
| --- | --- |
| Zoom to Selection | zoomToSelection |
| Unlock on Canvas | showLockIcon |
| Anchor Point Size | anchorSizePref |

[Unlock on Canvas] is also shortened. The full wording used by Preferences ("Select and Unlock Objects and Artboards on Canvas") appears as a tooltip.

Anchor Point Size is a four-step slider. The values written are 5 / 7 / 9 / 11, with 5 as the default. When the stored value matches none of the steps, the slider snaps to the closest one.

#### Artboard

| Item | Preference key |
| --- | --- |
| Move Locked and Hidden Artwork | moveLockedAndHiddenArt |
| Show Artboard Name | showArtboardLabelOnCanvas |
| Highlight Color | ArtboardBBColorRed / Green / Blue |
| Stroke Width (1–4) | ArtboardBBWidth |

The highlight color is picked from ten presets: Light Blue, Light Red, Green, Medium Blue, Magenta, Cyan, White, Light Gray, Black and Yellow. When the current value matches none of them, the preset with the smallest RGB difference is shown as selected.

#### [Type] category

| Item | Preference key |
| --- | --- |
| Auto Size New Area Type | text/autoSizing |
| Number of Recent Fonts | text/recentFontMenu/showNEntries |
| Enable Missing Glyph Protection | text/doFontLocking |
| Show Character Alternates | text/enableAlternateGlyph |

"Number of Recent Fonts" is a checkbox plus a numeric field. Unchecking it disables the field and saves 0 (list hidden). While checked, the accepted range is 1–30; out-of-range or non-numeric input falls back to 15, so a checked box can never save 0.

#### [User Interface] category

| Item | Preference key |
| --- | --- |
| Canvas Color (Match Brightness / White) | uiCanvasIsWhite |

The four-swatch brightness control (`uiBrightness`) is **hidden by default**. Its values are discrete presets (0.0 / 0.5 / 0.50999999 / 1.0) rather than a continuous scale, and writing `uiBrightness` alone does not apply the change on screen — Preferences (User Interface) has to be opened after [OK] and confirmed with the arrow keys + Return. Set `SHOW_BRIGHTNESS_UI` near the top of the script to `true` to bring it back.

#### Guides

| Item | Preference key |
| --- | --- |
| Color (Cyan / Light Blue) | Guide/Color/red, green, blue |
| Style (Lines / Dots) | Guide/Style (0 = Lines / 1 = Dots) |

The color is either Cyan (0, 1, 1) or Light Blue (0.29, 0.52, 1.0). When the current value does not match Light Blue, Cyan is shown as selected.

#### Smart Guides

| Item | Preference key |
| --- | --- |
| Object Highlighting | smartGuides/showObjectHighlighting |

#### [Performance] category

| Item | Preference key |
| --- | --- |
| Animated Zoom | Performance/AnimZoom |
| History States | maximumUndoDepth |
| Real-Time Drawing and Editing | LiveEdit_State_Machine |

History States accepts 1–1000; out-of-range or non-numeric input falls back to 100. When `maximumUndoDepth` cannot be read and returns 0, that 0 is treated as "key not present" and 100 is used instead.

#### [File Management] category

| Item | Preference key |
| --- | --- |
| Use System Defaults for 'Edit Original' | useSysDefEdit |
| Auto-activate Adobe Fonts | AutoActivateMissingFont |
| Save Location (Computer / Cloud) | AdobeSaveAsCloudDocumentPreference |
| Update Links (Automatic / Manual / Ask When Modified) | plugin/FileClipboard/linkoptions (0 = Automatic / 1 = Manual / 2 = Ask) |

#### Clipboard Handling

| Item | Preference key |
| --- | --- |
| Include SVG Code | plugin/FileClipboard/copySVGCode |

#### Limit to Path

| Item | Preference key |
| --- | --- |
| Object Selection by Path Only | hitShapeOnPreview |
| Type Object Selection by Path Only | hitTypeShapeOnPreview |

For these two keys 0 means ON and 1 means OFF, so the script inverts the value when reading and writing.

### Preset contents

| Item | Default | Preset 1 |
| --- | --- | --- |
| Show Rich Tool Tips | ON | OFF |
| Show the Home Screen | ON | OFF |
| Use Legacy "File > New" Interface | OFF | ON |
| 'Print Bleed' generative AI buttons | ON | OFF |
| Move Locked and Hidden Artwork | OFF | ON |
| Zoom to Selection | ON | OFF |
| Unlock on Canvas | OFF | OFF |
| Anchor Point Size | 5 | 7 |
| Object Selection by Path Only | OFF | OFF |
| Type Object Selection by Path Only | OFF | OFF |
| Show Artboard Name | ON | OFF |
| Highlight Color | Light Blue | Light Gray |
| Stroke Width | 1 | 1 |
| Auto Size New Area Type | OFF | ON |
| Number of Recent Fonts | 10 | 15 |
| Enable Missing Glyph Protection | ON | OFF |
| Show Character Alternates | ON | OFF |
| Canvas Color | Match Brightness | White |
| Guide Color | Cyan | Light Blue |
| Guide Style | Lines | Lines |
| Object Highlighting (Smart Guides) | ON | OFF |
| Animated Zoom | ON | OFF |
| History States | 100 | 50 |
| Real-Time Drawing and Editing | ON | OFF |
| Use System Defaults for 'Edit Original' | OFF | ON |
| Auto-activate Adobe Fonts | OFF | ON |
| Save Location | Cloud | Computer |
| Update Links | Ask When Modified | Automatic |
| Include SVG Code | OFF | ON |

[Default] roughly corresponds to Illustrator's out-of-the-box state; [Preset 1] is tuned for production work. Neither preset includes **UI brightness**, so that item stays as it is when a preset is selected.

### Flow

1. Build the dialog: the category list and pages in the sidebar view (filling the Default column), or the panels in the two-column view
2. Read the current preferences into the UI (`loadPreferencesIntoUI`)
3. Selecting a preset overwrites the UI with predefined values (nothing is written to preferences)
4. Switching views keeps the UI state, closes the dialog, and reopens it in the other view with that state restored (centered on the screen rather than at the last location)
5. [OK] writes every preference key and opens the Preferences panels when required

Every checkbox item is declared once, on a single line that carries its preference key, its control and its preset field. Loading, saving and preset application all read that same table, so a newly added item can never be left out of the save path.

### Notes

- Preference changes are not always reflected on screen right away, so [OK] runs zoom out → zoom in to force a redraw (skipped when no document is open).
- Preference reads and writes go through a shared guard, so keys missing in a given Illustrator version do not stop the script.
- Note, however, that Illustrator does not throw when reading an unknown key, and the value it returns is not consistent: it may be 0 / false or true / 1. A key absent from your version, or one never changed from its default, may therefore show a value that differs from the actual state, and that value is written back on [OK]. Keys where 0 is not a valid value (History States, for example) treat 0 as "not present" and fall back to their default.
- Closing with [Cancel] leaves the preferences untouched, even if a preset was selected.

### Article

- [【Illustrator】環境設定をまとめて変更するスクリプト（v1.5）｜DTP Transit 別館](https://note.com/dtp_tranist/n/n3b33862538f6) (Japanese)

### Change Log

- v1.10.8 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20250807): Initial release
- v1.6 (20260323): UI layout adjustments, localization improvements, removed incomplete features, fixed preference key (useSysDefEdit)
- v1.7.0 (20260422): Refined localization, naming, comments, and structure
- v1.8.0 (20260727): Reorganized naming, label definitions and UI layout (brightness swatches commented out, [Open File Handling] button removed)
- v1.8.1 (20260801): Added Anchor Point Size (four-step slider). Added guide style to the presets. Fixed History States dropping to 1 and the recent-fonts field saving 0 while checked. Removed the dialog position offset. Shortened long labels and moved the full wording to tooltips. Brightness swatches are now toggled with `SHOW_BRIGHTNESS_UI`
- v1.8.2 (20260924): Added [Unlock on Canvas] (Select and Unlock Objects and Artboards on Canvas) to [Selection & Anchor Display]. Added tooltips to the preset menu and Number of Recent Fonts. Reorganized the code (dialog building, loading and saving split into functions)
- v1.9.0 (20260927): Added stepper buttons to the number fields. The arrow keys now share the steppers' logic (to the next whole number; Shift to the next multiple of ten)
- v1.9.1 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.9.2 (20260928): The button row is now built with the shared part
- v1.9.3 (20260929): Dialog opacity changed to 98%
- v1.9.4 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.9.5 (20260930): Button rows with only right-side buttons are now centered
- v1.9.6 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.9.7 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.9.8 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.9.9 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.10.0 (2026-10-10) Added the sidebar view (category list, Setting | Default | Current columns, markers and counts for changed settings, [Revert All Changes]). The button at the lower left switches to the classic two-column view and carries unsaved changes over
- v1.10.1 (2026-10-10) The dialog now opens centered after switching layouts
- v1.10.2 (2026-10-10) Added Light Gray to the highlight colors. [Preset 1] now uses Light Gray and a stroke width of 1 (matching [Light] in the artboard display palette)
- v1.10.3 (2026-10-10) The dialog now opens in the two-column view the first time
- v1.10.5 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.10.6 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.10.7 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
