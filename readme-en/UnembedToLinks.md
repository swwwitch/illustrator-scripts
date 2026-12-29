# Unembed images back into links

[![Direct](https://img.shields.io/badge/Direct%20Link-UnembedToLinks.jsx-ffcc00.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/jsx/link/UnembedToLinks.jsx)

[![Japanese](https://img.shields.io/badge/README-Japanese-4b8bbe.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/readme-ja/UnembedToLinks.md)

[![Direct](https://img.shields.io/badge/Back%20to%20home-All%20scripts-cccccc.svg)](https://github.com/swwwitch/illustrator-scripts/blob/master/README.md)

---

### Description

- Script that replaces embedded raster images with linked images by generating and playing a temporary action (`adobe_placeDocument`).
- Because the action places the file with "replace selection" (rplc), Illustrator itself preserves the position, size, rotation and stacking order — the script does not restore them.
- The scope is chosen in a dialog: the current selection, the current artboard, or every embedded image in the document.
- Images whose original file is still known are linked to that file; when it is unknown, the embedded image itself is exported as a PSD and linked.
- With "collect after relinking" enabled, the linked file is copied into a "Links" folder next to the Illustrator document and the link is repointed to the copy.

### Main Features

- Scope chosen in a dialog
  - **Selected images only** (groups are searched recursively)
  - **Embedded images on the current artboard** (items overlapping the active artboard, tested with `geometricBounds`, so effects are not included)
  - **All embedded images**
- Target file list with two columns (file name / path)
  - **Full path**: shows the absolute path
  - **Shorten Dropbox path**: hides the path up to the Dropbox folder; when off, the home folder is shortened to `~`
- Images with an unknown original are always exported as a PSD into the "Links" folder and linked
  - The list shows the planned file name (`name.psd`) and "(export as PSD)"
  - The name is looked up in this order: a name with a file extension → the original file name shown in the Links panel → layer name → XMP manifest → `image1`, `image2`…
  - The Links panel's file name comes from the embedded entries of the XMP manifest, matched to the embedded images by order. It is not used when the counts differ, when it disagrees with an image whose name is known, or when the document is unsaved and the order cannot be confirmed
  - Several placements of the same image (same name, color space and 100% size) are linked to a single PSD; rotation and reflection are removed before export, so rotated placements share it too
  - The extension is stripped and characters that are illegal in file names (`\ / : * ? " < > |`) are replaced with underscores
  - An incremental suffix (e.g. `myPhoto(2).psd`) is added when a file of the same name exists, so existing files are never overwritten
- Collect after relinking (copy into the "Links" folder next to the document)
  - A `-1`, `-2`… suffix is added when a different file of the same name already exists
  - Files that can be considered identical (same path, or same size and modification date) are not copied again
- Reports the result (success / skipped / failed counts and details) in a single alert
  - When the relink succeeded but only the collect step failed, it is reported as a warning and still counted as a success
- The temporary action file (.aia) is always removed and the action set unloaded after playback

### Workflow

1. Collect the target images and resolve the export names for the whole document up front
2. Get the original file of each image (`item.file`); when unavailable, export a PSD as follows
   1. Duplicate the image into a temporary document
   2. Remove the scale, rotation, skew and reflection, then fit the artboard to the image
   3. Export a PSD into the "Links" folder and close the temporary document
3. Select only the target image, build the temporary `adobe_placeDocument` action, then `loadAction` → `doScript` → `unloadAction`
4. Put the original scale, rotation, skew, reflection and position back on images replaced with an exported PSD
5. When collecting is enabled and the file is not a freshly exported PSD, copy it into the "Links" folder and repoint the link
5. Select the resulting linked images and show the summary

### Settings

Editable in the "Settings" block at the top of the script.

| Variable | Default | Description |
| --- | --- | --- |
| `ACTION_SET_NAME` | `"UnembedToLinksTempSet"` | Name of the temporary action set |
| `ACTION_NAME` | `"UnembedToLinksPlace"` | Name of the temporary action |
| `ACTION_FILE_NAME` | `"~/UnembedToLinksTemp.aia"` | Path of the temporary action file |
| `LINKS_FOLDER_NAME` | `"Links"` | Folder used for collecting and exporting |
| `EXPORT_RESOLUTION` | `72` | PSD export resolution (ppi). The image is reset to 100% before export, so the original pixel dimensions are kept |
| `USE_XMP_NAMES` | `true` | Use the original file names from the XMP manifest for images with no name |
| `DROPBOX_MOUNT_PATH` | Empty string (auto detect) | Local Dropbox path removed in the file list; when empty, it is found automatically in the home folder |
| `DROPBOX_SKIP_FOLDERS` | `["Dropbox-shared"]` | Shared folders also dropped from displayed paths |

### Notes

- When the document has not been saved, the "Links" folder cannot be located, so collecting and PSD export fail.
- Locked or hidden layers, groups and items cannot be replaced by the action and are reported as failures with the reason.
- Running the script repeatedly on the same document exports a new PSD each time for images with an unknown original (`image1.psd`, then `image1(2).psd`).
- PSD export supports CMYK / RGB / Grayscale only; other color spaces are reported as skipped.
- When the original is unknown and exactly one image is being processed, a manual file selection is offered if the export fails.
- Names from the XMP manifest are assigned in order **only when the number of unique candidates matches the number of unnamed images**; otherwise `image1`, `image2`… is used.
- Artboard membership is a rectangle overlap test, so an image spanning several artboards belongs to each of them.
- Effects such as drop shadows are rasterized into the exported PSD.

### Credits

- The PSD export logic is based on code by m1b.
- [Adobe Community: Is it possible to convert rasterItem to placedItem?](https://community.adobe.com/t5/illustrator-discussions/is-it-possible-to-convert-rasteritem-to-placeditem/m-p/13081172)

### Change Log

- v1.0.22 (2026-12-30): Shows an alert and quits when opened in an app other than Illustrator (shared part added)
- v1.0.0 (20260727): Initial version
- v1.0.2 (20260928): The dialog now reopens where it was last closed and moves sideways to avoid covering the selection; opacity unified at 97%
- v1.0.3 (20260928): Temporary actions now go through a shared load/play/unload routine, so the action set and temporary file are cleaned up even on failure
- v1.0.3 (20260928): The button row is now built with the shared part
- v1.0.4 (20260929): Dialog opacity changed to 98%
- v1.0.5 (20260930): Fixed an error when running with characters selected by the Type tool
- v1.0.6 (20260930): Button rows with only right-side buttons are now centered
- v1.0.7 (2026-10-01): Button rows with only right-side buttons are now centered in dialogs up to 200 px wide (inside the margins) and right-aligned in wider ones
- v1.0.8 (2026-10-01): Unified the window and panel margins and spacing with the shared layout part
- v1.0.9 (2026-10-01): Added space below the button row to match Illustrator's own dialogs
- v1.0.10 (2026-10-04) Japanese labels now end with " :" (half-width space and colon) (shared part update)
- v1.0.11 (2026-10-16) Right-only button rows are now centered when the dialog's inner width is up to 240 px (was 200 px) (shared part update)
- v1.0.12 (2026-10-29) Rewrote a nested ternary as if/else so the target (selection, artboard, all) is applied as chosen
- v1.0.14 (2026-11-20): Clicking the script name and version at the bottom left opens About This Script (copy the script name, open the README and other links, show in Finder; shared part updated)
- v1.0.15 (2026-12-02): The version, the README and other links, and the name used for saved settings now keep working even when the SCRIPTMETA block at the top is removed for redistribution (shared part updated)
- v1.0.16 (2026-12-17): Fixed Dropbox paths not being shortened when the team Dropbox holds more than one folder
- v1.0.17 (2026-12-17): Shortened Dropbox paths now also drop the `Dropbox-shared/` shared folder
- v1.0.18 (2026-12-22): Images with an unknown source are exported under the original file name shown in the Links panel. Several placements of the same image are linked to a single PSD
- v1.0.19 (2026-12-22): Fixed the remaining images not getting the Links panel's name when the script is run again without saving after unembedding some of them
- v1.0.20 (2026-12-22): The exported PSD now has rotation, skew and reflection removed too, and they are put back after placing. Fixed rotated and unrotated placements of one image being exported as separate PSDs
- v1.0.21 (2026-12-23): Fixed images inside the group made by embedding a PSD failing with "Could not select the target image". Also fixed images outside isolation mode failing; the script now leaves isolation mode first
