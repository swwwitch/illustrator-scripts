# Flatten nested groups, choosing how in a dialog box

[![Direct](https://img.shields.io/badge/Direct%20Link-SimplifyGroupsDialog.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/group/SimplifyGroupsDialog.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SimplifyGroupsDialog.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Ungroups the subgroups inside a group, leaving one group without nesting. You choose whether to keep the outer group or rebuild it. To run without any settings, use [SimplifyGroups](SimplifyGroups.md).

### Main Features

- Keep the outer group, or rebuild everything as one group
- Keep clipping groups so that masks are not released
- Choose whether locked or hidden subgroups are kept or ungrouped

### How to Use

1. Select the groups
2. Run the script and choose the Method and Options
3. Click OK

### Options

The dialog box has the following items.

| Item | What it does |
|---|---|
| Keep outer group (default) | Keeps the name and appearance of the selected group and ungroups only its subgroups. Other selected objects are moved into the group (with several groups, everything goes into a new group) |
| Rebuild as one group | Ungroups everything, including the selected groups, and puts it all into one new group. The original names and appearance are lost |
| Keep clipping groups (on by default) | Keeps clipping groups. Subgroups inside them are ungrouped |
| Keep locked or hidden subgroups (on by default) | When off, they are ungrouped and their locked or hidden state is passed on to their contents |

### Notes

- Nothing happens when there is nothing to flatten, for example when no group is selected
- The defaults can be changed in the "User Settings" block at the top of the script

### Update History

- v1.0.14 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.13 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.12 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (shared part updated)
- v1.0.11 (2026-11-05): Moved the version from the title bar to the bottom left of the dialog box, small and dimmed (shared part added)
- v1.0.10 (2026-10-16): Right-only button rows are now centered when the dialog box's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.9 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-09-22): Initial version
