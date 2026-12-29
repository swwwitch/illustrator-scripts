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
- Merge: when the destination (Move Folder... / Change...) already has a skills folder, the two are merged and the link points there
  - Skills missing there are copied
  - For the same name with different contents, the one with newer files is kept (the replaced one goes to the backup)
  - The current skills folder is moved whole to skills-merge-backup-<time>/source next to it (nothing is deleted)
- Create Link...: when ~/Library/Preferences/Adobe Illustrator/skills is missing (or a broken link), choose a skills folder in Dropbox or elsewhere and only a symbolic link is made (nothing is moved). Use it on a second Mac to share the skills the first Mac put in Dropbox
- Location shows where the skills folder is ("(symbolic link)" once moved, "Not found" when missing, "Broken link" when the link target is gone). Hover over it to see the whole path when it is shortened
- After moving, merging or linking, the list is read again and shown

### Usage

1. Run the script
2. Select a skill in the list to see its version and description below
3. Press Esc to close the dialog

To move the skills folder:

1. Click Move Folder... (or Change... to the right of Location once it has been moved)
2. Choose the destination. Choosing a folder named skills uses it as is; any other folder uses the skills inside it
3. Check the source and destination, then click Yes (when the destination already has skills, you are asked to merge)
4. You are told when it is done, and the list is shown again

To use a skills folder in Dropbox on a Mac without one:

1. Click Create Link... to the right of Location
2. Choose the skills folder (or the folder that holds it). It is created when missing
3. Check and click Yes. Only the symbolic link is made, and the list is shown again

### Notes

- Moving the skills folder needs the helper app `/Applications/AiSkillsFolderMover.app`, because ExtendScript alone can neither move a folder nor create a symbolic link. Build it from [helpers/AiSkillsFolderMover.applescript](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/AiSkillsFolderMover.applescript):

```
osacompile -o /Applications/AiSkillsFolderMover.app helpers/AiSkillsFolderMover.applescript
```

  A built copy is also available as [helpers/AiSkillsFolderMover.app.zip](https://github.com/swwwitch/illustrator-scripts/blob/master/helpers/AiSkillsFolderMover.app.zip). Unzip it and put it in /Applications. A downloaded app may not open the first time; right-click it in Finder and choose Open once.

- The helper can only move the skills folder (and its link target).
- Nothing is changed when you choose a folder inside (or around) the skills folder or the current skills folder itself, or when you use Create Link... while a skills folder exists.
- If the symbolic link cannot be made, the folder is moved back.
- Close any skill you are editing in the AI Assistant before moving the folder.
- Point other Macs to the same Dropbox folder to share your skills.

### Update History

- v1.1.1 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.1.0 (2026-12-07) Added merging when the destination already has skills, and Create Link... when skills is missing (or a broken link). The list is shown again after moving. Fixed the result of the helper not being read, which reported a failure even when the move had worked (rebuild the helper app too)
- v1.0.0 (2026-12-07) First release
