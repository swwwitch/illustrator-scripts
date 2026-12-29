# Sort numbers, letters or Japanese numerals and renumber them in sequence

[![Direct](https://img.shields.io/badge/Direct%20Link-SmartRenumber.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/increment/SmartRenumber.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/SmartRenumber.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Overview

Sorts the selected text — digits, letters, Japanese numerals, or clock times — in a chosen order and renumbers it as a sequence. Every change in the dialog shows up in the preview right away.

### Main features

- Radios under Base Value pick the format (`123` / `ABC` / `abc` / `一二三` / `I II III` / `壱弐参` / `0:00`), dropping `1`, `A`, `a`, `一`, `I`, `壱`, or `0:00` into the start value
- Typing straight into the start value switches the format too (`C` gives C, D, E…)
- Letters carry over from `Z` to `AA`, `AB`, and so on
- Japanese numerals are composed as `十`, `二十一`, `百三`, `一万`, and so on
- Roman numerals run `I, II, III, IV`…, written in capitals however they are typed
- Formal Japanese numerals run `壱, 弐, 参, 四 … 九, 拾, 拾壱`…, using the four legally distinct characters 壱弐参拾
- Clock times count in minutes: `15:10`, `15:20`, and so on (`0:00` follows `23:50`; an hour typed with a leading zero such as `09:00` keeps two digits)
- The start value can be `0` or negative (`-3`)
- Increment sets the amount added for each next number (`2` gives 1, 3, 5...; `-1` gives 10, 9, 8...). Numbers accept fractions such as `0.5`; letters, Japanese, Roman and formal numerals take whole numbers; clock times count in minutes and also accept `1:30`
- Six sort orders: current value, horizontal, vertical, Z-pattern, N-pattern, and stacking order
- Reverse turns the order around before renumbering
- A width typed with leading zeros into the start value is always kept (`01` → 01, 02, 03)
- Zero Padding widens the sequence to the widest number, and is dimmed when the width would not change
- Adjust Stacking (on OK) rearranges the stacking to follow the new numbers; it sits under the sort orders and starts checked
- Prefix and Suffix add text before and after the number
- The start value defaults to the smallest value in the selection, in its own format
- The stepper arrows next to the start value and the Up/Down keys step the value (numbers go to the next whole number, Shift snaps to a multiple of ten, Option steps by 0.1, and the typed width is kept; letters, Japanese, Roman and formal numerals step one at a time; clock times step one minute, Shift snaps to 10 minutes)
- Tooltips on every option
- Dialog with a live preview (Cancel restores the original text)
- Japanese / English UI

### Usage

1. Select the text objects.
2. Run `SmartRenumber.jsx`.
3. Set the start value and increment under Base Value and pick the sort order, checking the preview as you go.
4. Click OK to apply.

### Settings

| Option | Description |
| --- | --- |
| Format (123 / ABC / abc / 一二三 / I II III / 壱弐参 / 0:00) | The format to write; choosing one drops its lowest value into the start value |
| Start Value | The first value of the new sequence: a number (`1` / `0` / `-3`), a letter (`A` / `a`), a Japanese numeral (`一` / `壱`), a Roman numeral (`I`), or a clock time (`15:10`) |
| Increment | The amount added for each next number (`1` by default). A negative value counts down. Formats other than digits take whole numbers. Clock times count in minutes (`10` for every 10 minutes, `1:30` for every hour and a half) |
| Sort Order | The order the numbers are assigned in (see below) |
| Reverse | Turns the order around before renumbering |
| Zero Padding | Widens the sequence to the widest number (digits only); the typed width is kept either way |
| Adjust Stacking (on OK) | Reorders the stacking to follow the new numbers, lowest number frontmost. Checked by default |
| Prefix | Text placed before the number |
| Suffix | Text placed after the number |

### Sort orders

| Sort order | Description |
| --- | --- |
| Current Value Order | Ascending order of the current values; letters go alphabetically Japanese numerals by their value, and clock times earliest first |
| Horizontal (Left to Right) | From the leftmost object to the right |
| Vertical (Top to Bottom) | From the topmost object down |
| Z-Pattern (Left to Right, Top to Bottom) | Left to right within a row, then down to the next row |
| N-Pattern (Top to Bottom, Left to Right) | Top to bottom within a column, then right to the next column |
| Stacking Order (Front to Back) | From the frontmost object backward |

### Notes

- Only text objects made up entirely of digits, entirely of letters, entirely of Japanese numerals, or a clock time alone (`15:10`) are picked up. Mixed contents such as `No.1`, `Item 3`, or `A1` are ignored, so a run that added a prefix or suffix cannot be re-run on its own result; strip it back to a bare number first.
- Full-width digits (`１`) are not supported.
- Letters such as `I` and `X` read as either letters or Roman numerals, so the `I II III` radio decides which one applies.
- The formal numerals share `四`-`九`, `百`, `千` and `万` with the plain ones, so the `一二三` / `壱弐参` radio decides which style continues.
- Existing Roman numerals sort as letters under Current Value Order; sorting by position is unaffected.
- Adjust Stacking is not reflected in the preview: the stacking looks the same on screen, so it runs on OK only.
- Cancelling or closing the dialog writes the recorded original strings back.
- With Adjust Stacking and a selection spanning several layers or groups, each container is reordered on its own.
- For the Z-pattern and N-pattern, objects within 10 pt of each other count as the same row or column.
- Positions are compared using each text object's top-left corner (`left` / `top`).
- Use SmartIncrementText.jsx to duplicate while generating a new sequence.

### Article

- [Renumber selected text with an Illustrator script (Japanese)](https://note.com/dtp_tranist/n/nf3b6601cd165)

### Changelog

- v2.2.3 (2026-12-30) Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v2.2.2 (2026-12-09) The stepper buttons are no longer redrawn before the dialog appears, which could slow down opening it (shared part updated)
- v2.2.1 (2026-12-02) The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v2.2.0 (2026-11-23) Added Increment to Base Value (the amount added for each next number; negative counts down, numbers accept fractions). Added clock times (`15:10` → `15:20`...) and a `0:00` format radio. The start value now keeps its width only when typed with leading zeros such as `01` (starting from `-10` no longer gives `-09`)
- v2.1.8 (2026-11-20) Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v2.1.7 (2026-11-05) Moved the version from the title bar to the bottom left of the dialog, small and dimmed (shared part added)
- v2.1.6 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v2.1.5 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v2.1.4 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v2.1.3 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v2.1.2 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v2.1.1 (2026-09-30): Added stepper arrows to the start value, sharing one routine with the Up/Down keys (numbers go to the next whole number, Shift snaps to 10s, Option steps by 0.1, a typed width such as `01` is kept; letters, Japanese, Roman and formal numerals step one at a time). Switched the dialog margins, the button row (now centered), and the remembered position and opacity to the shared parts. Reworded the English UI (the Add Text panel and the Z-/N-pattern radios) and the tooltips. Reorganised the internal naming and structure
- v2.1.0 (2026-09-21): Added letters (A, B, C / a, b, c), Japanese numerals (一, 二, 三), Roman numerals (I, II, III) and formal numerals (壱, 弐, 参), and renamed Start Number to Start Value. Added an Options panel holding Reverse and Zero Padding, plus a new Adjust Stacking option under the sort orders (checked by default). Moved the start value into a Base Value panel with format radios (123 / ABC / abc / 一二三 / I II III / 壱弐参). Rebuilt the dialog as two columns with the buttons underneath. The width typed into the start value is now always kept, and Zero Padding is dimmed when the width would not change. Fixed the value being rewritten by keys other than Up/Down, arrow keys filling an empty field, Stacking Order following the selection order instead of the stacking order, and ragged zero padding for a negative start value. Replaced the app.undo() preview rollback with restoring the recorded strings, fixing text that could vanish while the start value was being edited. Reorganised the internal naming and structure
- v2.0 (2026-01-09)
