# Save all open documents as .ai and close them

[![Direct](https://img.shields.io/badge/Direct%20Link-SaveAllAsAIAndClose.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/export/SaveAllAsAIAndClose.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SaveAllAsAIAndClose.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Saves every open document as an .ai file in its original folder, then closes it. It is also handy for turning opened EPS or PDF files into .ai files.

### Main Features

- Keeps the file name and folder, changing only the extension to .ai
- Leaves documents that could not be saved open, and lists them at the end
- Skips documents that have never been saved, and lists them at the end

### How to Use

1. Open the documents you want to save and close
2. Run the script (no dialog box appears)

### Options

The save settings can be changed in the "User Settings" block at the top of the script.

| Variable | Default | Meaning |
|---|---|---|
| `PDF_COMPATIBLE` | `true` | Create PDF Compatible File |
| `EMBED_LINKED_FILES` | `false` | Include Linked Files |
| `EMBED_ICC_PROFILE` | `false` | Embed ICC Profiles |
| `USE_COMPRESSION` | `true` | Use Compression |

### Notes

- An existing .ai file with the same name is overwritten without asking

### Update History

- v1.0.3 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.2 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.1 (2026-10-04): Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.0 (2026-10-01): Initial version
