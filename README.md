# Image Converter for STEP

Version 1.3

A small Windows program that prepares product images for upload to STEP. It
does the same work as the three Python scripts in the `new-person` folder
(`convert_to_jpg.py`, `sap_code_report.py`, `ZIP_file_400.py`), but with
buttons instead of a terminal. No Python is needed on the computer that runs it.

## For users

### Start

Double-click `Image_Converter_for_STEP_v1.3.exe` (the number is the
version; use the highest one you have). The first time, Windows may show
a blue "Windows protected your PC" screen, because the program is not signed
by a software publisher. Click **More info**, then **Run anyway**. If your
laptop does not allow this, ask your IT department.

### One round, step by step

1. **Choose your folder.** Click **Browse…** and pick your own person folder,
   for example `Jan Peeters`. Picking its `Images` folder works too. The
   program remembers your choice for next time. The line below the folder
   shows how many images are waiting at each stage.
2. **Convert images.** Put the downloaded images in `2_Image_Downloads`, then
   click **Convert images**. Everything becomes a .jpg with a white
   background. It reads .png, .webp, .avif, .tif/.tiff, .gif, .bmp,
   .heic/.heif and .jpg; of an animated GIF or a multi-page TIFF only the
   first image is used. The originals move to `4_Converted_Done` as a backup, and an
   Excel report is made. Click **Open report** to see per SAP code which
   images are missing (in red).

   Every converted image is also checked against the Lyreco Asset
   Guidelines: 1500 to 3000 px on the longest side, 300 dpi, the product
   filling at least 90% of the picture, a real JPEG, and a name like
   `123456.jpg` or `123456_d1.jpg`. Nothing is changed; problems are shown in
   the messages and in a warning at the end. The report's **Warnings** sheet
   lists every problem of the round: one row per file, one column per kind
   of check (missing images too), and the **Guidelines** sheet has the measurements of every image. On a background that is not white the product size
   cannot be measured, so those images say "check by eye". dpi is judged
   only when the file contains one; otherwise the report says "unknown". The
   tool never writes 300 dpi into a file, since that number does not change
   the pixels. The guide's CMYK
   rule is not checked: converting to JPG always gives RGB, which is what
   the webshop uses.
3. **Make zip files.** Click **Make zip files**. The images are bundled into
   zip files of at most 400, in `3_ZIP_uploads_STEP`, and moved to the
   `5_Uploaded` archive. Click **Open zip folder** and upload the zips to STEP.
4. **After uploading.** Every zip still waiting in `3_ZIP_uploads_STEP` has
   its own tick box. Tick the zips you have uploaded (or click **Tick all**),
   then click **Move ticked zips to DONE**. They move to
   `3_ZIP_uploads_STEP\DONE`, so only zips that still need uploading remain.

### Options

- **Keep originals in 2_Image_Downloads:** converts, but leaves the original
  files where they are.
- **Delete old zip files first:** removes zip files from an earlier round that
  are still in `3_ZIP_uploads_STEP` before making new ones.

### Good to know

- The program only works inside the folder you chose. It never touches
  anyone else's files.
- Nothing is deleted without a backup: originals go to `4_Converted_Done`, and
  a backup zip of the downloads is made before every conversion.
- A file that cannot be converted stays in `2_Image_Downloads`, and the
  messages at the bottom say why.
- If the folder you pick has no image folders yet, the program offers to
  create them.

## For whoever maintains it

| File | What it does |
|---|---|
| `app.py` | The window. Runs the work in a background thread. |
| `image_convert.py` | Conversion rules, ported from `convert_to_jpg.py`. |
| `sap_code_report.py` | The Excel report, ported from the template's `sap_code_report.py`. |
| `asset_guidelines.py` | The check against the Lyreco Asset Guidelines; only reports. |
| `zip_batches.py` | Zipping and moving to DONE, ported from `ZIP_file_400.py`. |
| `folders.py` | The folder layout, and finding it from whatever folder was picked. |
| `lyreco_theme.py` | Lyreco colours and fonts, from STEP Content Studio. |
| `version.py` | The version number, in one place. |

The rules are the same as in the scripts of the `new-person` template. A
change to one belongs in the other too, or the two will drift apart.

- **Run from source:** double-click `start_tool.bat`. This needs Python with
  `pillow`, `pillow-heif` and `openpyxl`.
- **Build the exe:** double-click `build_exe.bat`. It sets up a clean build
  environment in `%LOCALAPPDATA%\ImageConverterSTEP-build` (outside OneDrive
  on purpose), builds `dist\Image_Converter_for_STEP_v<version>.exe` (the
  version from `version.py`), and then runs a self-test that converts one
  image of every format. The build is good when the self-test says **PASS**.
  Earlier versions in `dist\` stay as they are.
- **Release a change:** raise `APP_VERSION` in `version.py`, add a line to the
  history below, rebuild, and share the new exe.

Each user's last-used folder is stored in
`%APPDATA%\ImageConverterSTEP\settings.json`, not next to the exe, so the exe
can sit in a shared folder.

## Version history

- **1.3** (2026-10-12): checks every converted image against the Lyreco
  Asset Guidelines (size, dpi, product fill, real JPEG, naming) and reports
  the problems in the messages, a warning and a new Guidelines sheet.
- **1.2** (2026-10-12): also converts .tif/.tiff, .gif, .bmp and .heic/.heif.
  CMYK images are converted through their own colour profile, 16-bit images
  no longer turn white, and a colour profile is only kept when it is RGB.
- **1.1** (2026-10-07): step 4 has a tick box per zip, so zips uploaded at
  different moments can be moved to DONE one by one. Larger tick boxes.
- **1.0** (2026-10-07): first version. Convert, report, zip and move to DONE,
  with the same rules as the `new-person` scripts.
