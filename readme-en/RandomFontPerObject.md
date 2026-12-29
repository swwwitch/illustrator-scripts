# Apply a random font to each object

[![Direct](https://img.shields.io/badge/Direct%20Link-RandomFontPerObject.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/text/single-function/RandomFontPerObject.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/RandomFontPerObject.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Applies a random font to each selected text object. All the text in an object gets the same font. This is the font swap from [Auto Touch Type Tool](AutoTouchType.md), extracted and changed from per character to per object. The same feature is also in [the script that randomizes position, scale, rotation and more](RandomizeObjects.md).

### Main Features

- Picks one font per object. Text inside groups is included.
- **Japanese only** limits the candidates to Japanese fonts. It starts on when the selected text contains Japanese.
- **Exclude kana fonts** leaves out kana-only fonts without kanji (such as ML Chocolate and Hommaru Kana). It starts on.
- **Random** draws different fonts with the same settings.

### Usage

1. Select text objects.
2. Run the script. The fonts change as soon as the dialog opens.
3. Adjust with **Random**, **Japanese only** and **Exclude kana fonts**.
4. Click **OK** to confirm, or **Cancel** to restore the original fonts.

### Notes

- When characters are selected with the Type tool, that range counts as one object.
- Locked and hidden text is skipped.
- Japanese fonts are detected from the font name.

### Update History

- v1.1.4 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (2026-11-07): Initial release
- v1.0.1 (2026-11-08): Japanese font detection no longer counts Fontworks Chinese and Korean fonts, Fontworks non-Japanese scripts such as FWArabic, Korean fonts such as BM Dohyeon (배달의민족 도현), Fontworks emoji, kana-only fonts without kanji, Chinese fonts such as PingFang, LiHei and Hiragino Sans GB, Shizuka Gothic (靜呉竹), Tsukimi, or fonts whose names contain Thai or 體
- v1.0.2 (2026-11-08): Japanese font detection no longer counts fonts whose names start with HG
- v1.0.3 (2026-11-08): Japanese font detection no longer counts the kana-only fonts SDUdai, SDTenga and SDSeimu
- v1.1.0 (2026-11-08): Added "Exclude kana fonts" (on by default), which leaves out kana-only fonts without kanji (such as ML Chocolate, ML Tokatsuki Kana, Seiren Mincho Kana, Hommaru Kana and Seimei Kana). Fonts that were left out only because their names contain Kana, such as FOT-Kanae Reisho, now count as Japanese
- v1.1.1 (2026-11-13): "Exclude kana fonts" also leaves out the TypeBank Ajioka kana series (Komachi, Ryokan, Yukinari, Kodoken and Tsukiji, such as TB Komachi G Std and Komachi-GM)
- v1.1.2 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.1.3 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
