# Replace the selected objects with the clipboard contents

[![Direct](https://img.shields.io/badge/Direct%20Link-Paste2Replace.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/Paste2Replace.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/Paste2Replace.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Replaces each selected object with the object you copied. Use it to swap placeholder shapes for icons or images in one go.

### Main Features

- Scales to the long side of the original object and aligns the centers (proportions are kept)
- Replaces every object when several are selected
- Places several copied objects as one set, keeping their arrangement
- Clip groups are measured by their mask

### How to Use

1. Copy the object to use as the replacement
2. Select the objects to replace
3. Run the script (no dialog box appears)

### Notes

- The script does not run if the selection includes text. To handle text as well, use [ReplaceWithPaste](ReplaceWithPaste.md)
- If the clipboard is empty, the script stops without deleting the original objects

### Update History

- v1.0.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.3 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.2 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2024-10-27): Initial version
