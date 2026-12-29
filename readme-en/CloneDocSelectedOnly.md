# Duplicate the document keeping only the selection

[![Direct](https://img.shields.io/badge/Direct%20Link-CloneDocSelectedOnly.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/document/CloneDocSelectedOnly.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/CloneDocSelectedOnly.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

- An Illustrator script that creates a duplicate document containing only the selected objects.
- Saves the original document temporarily, then removes unnecessary objects to create a clean copy.

### Main Features

- Create a duplicate document with only selected objects
- Remove hidden and unselected objects
- Option to remove locked items
- Japanese and English UI support

### Process Flow

1. Check active document and selected objects
2. Generate temporary file name and save document
3. Open the duplicate document
4. Remove unselected and hidden items
5. Optionally remove locked items

### Article

https://note.com/dtp_tranist/n/nb71dac0648f4

### Update History

- v1.0.7 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20231226): Initial release
- v1.0.1 (20250702): Minor adjustments
- v1.0.2 (20260919): Tidied up internal names (no change in behavior)
- v1.0.3 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.4 (2026-10-18) Target application changed to Illustrator. Fixed unselected objects being left behind and selected ones being removed; sublayers and items inside groups are now handled
- v1.0.5 (2026-10-18) The alert for unsaved changes now says so. The temp file is always saved in Illustrator format (.ai), even when the original is PDF or EPS
- v1.0.6 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
