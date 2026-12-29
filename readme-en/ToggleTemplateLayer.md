# Toggle the active layer's template attribute

[![Direct](https://img.shields.io/badge/Direct%20Link-ToggleTemplateLayer.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/layers/ToggleTemplateLayer.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/ToggleTemplateLayer.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- Turns the active layer's template attribute (locked, non-printing, dimmed images) on or off.
- A small dialog chooses ON (make template) or OFF (release).
- Executed through a dynamic action.
- Reads the active layer name before running and applies only the attributes, without renaming.
- ON does nothing on a locked layer; OFF works even on a locked (template) layer.
- Hidden layers are excluded from both ON and OFF.

### Update History

- v1.3.11 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0 (20240721): Initial version
- v1.1 (20260601): Reorganized the temporary-action creation and execution into a standard pattern
- v1.2 (20260601): Read the active layer name dynamically and inject it into parameter-3
- v1.3 (20260601): Added template OFF, with a small dialog to choose ON/OFF
- v1.3.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.3.3 (20260928): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure
- v1.3.3 (20260928): The button row is now built with the shared part
- v1.3.4 (20260929): Dialog opacity changed to 98%
- v1.3.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.3.6 (20261001): Added space below the button row to match Illustrator's own dialogs
- v1.3.7 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.3.8 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v1.3.9 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.3.10 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)

### Script info

- Version: v1.3.7
