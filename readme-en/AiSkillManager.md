# List AI Assistant skills and change where they are stored

[![Direct](https://img.shields.io/badge/Direct%20Link-AiSkillManager.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/misc/AiSkillManager.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/AiSkillManager.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Lists the skills saved for the Illustrator AI Assistant in a dialog. It can also move the skills folder to Dropbox or elsewhere and leave a symbolic link in its place.

Each skill is saved as its own folder here:

`~/Library/Preferences/Adobe Illustrator/skills/<skill name>/SKILL.md`

### Features

- Lists the folders in the skills folder as skills, sorted by name
- Shows the version from the top of each SKILL.md in a column, and the version and description of the selected skill under Selected Skill
- Folders without SKILL.md show "—" in the version column and "(No SKILL.md)" under Selected Skill
- Open Skills Folder: opens the skills folder (its link target once moved) in Path Finder when it is running, otherwise in Finder
- Move Folder...: moves the skills folder into a folder you choose and leaves a symbolic link in its place
- Change...: once moved, moves the linked skills folder somewhere else and points the symbolic link to it
- Location shows where the skills folder is ("(symbolic link)" once moved). Hover over it to see the whole path when it is shortened

### Usage

1. Run the script
2. Select a skill in the list to see its version and description below
3. Press Esc to close the dialog

To move the skills folder:

1. Click Move Folder... (or Change... to the right of Location once it has been moved)
2. Choose the destination folder (skills is created inside it)
3. Check the source and destination, then click Yes
4. You are told when it is done, and the dialog closes

### Notes

- Moving the skills folder needs the helper app `/Applications/AiSkillsFolderMover.app`, because ExtendScript alone can neither move a folder nor create a symbolic link. Build it from [helpers/AiSkillsFolderMover.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/AiSkillsFolderMover.applescript):

```
osacompile -o /Applications/AiSkillsFolderMover.app helpers/AiSkillsFolderMover.applescript
```

- The helper can only move the skills folder (and its link target).
- Nothing is changed when the destination already has an item named skills, when you choose a folder inside the skills folder, or when the link target is missing.
- If the symbolic link cannot be made, the folder is moved back.
- Close any skill you are editing in the AI Assistant before moving the folder.
- Point other Macs to the same Dropbox folder to share your skills.

### Update History

- v1.0.0 (2026-12-07) First release
