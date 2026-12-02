# Assets Converter for STEP

Version 1.8

A small Windows program that prepares product images for upload to STEP. It
does the same work as the three Python scripts in the `new-person` folder
(`convert_to_jpg.py`, `sap_code_report.py`, `ZIP_file_400.py`), but with
buttons instead of a terminal. No Python is needed on the computer that runs it.

## For users

### Start

Double-click `Assets_Converter_for_STEP_v1.8.exe` (the number is the
version; use the highest one you have), from
`PRODUCT CONTENT\___TOOLS\Assets Converter for STEP`, where the manual and
the quick guide are too. The first time, Windows may show
a blue "Windows protected your PC" screen, because the program is not signed
by a software publisher. Click **More info**, then **Run anyway**. If your
laptop does not allow this, ask your IT department.

### One round, step by step

1. **Choose your folder.** Click **Browse…** and pick your own person folder,
   for example `Jan Peeters`. Picking its `Images` folder works too. The
   program remembers your choice for next time. The line below the folder
   shows how many images are waiting at each stage.
2. **Download & rename.** For supplier images that do not have SAP names
   yet. Click **Open list**: it opens `Rename_list.xlsx` in
   `0_Supplier_Downloads`. Per row of the **Images** sheet, fill in the
   **SAP Code** (and the **PG ID** for variants; both can be pasted from
   STEP), the **Image number** (0 or empty for the main image, 1, 2, 3 ...
   for the others) and the **Source**, which is a web address or the
   supplier's file name of a picture you put in `0_Supplier_Downloads` or
   already in `2_Image_Downloads` (`h-Green 12924.png`; only the extension
   may differ). The tool makes the name:
   `14731396`, `14731396_d1`, `14731396_d2`, ... and writes it in **New
   name** (a variant row gets all its names). Type a New name yourself only
   for a different name (`14731396_d1`, or just `_d1`); when filled in, it
   wins. One source may be on several rows, for several SAP codes.

   **Variants:** fill in the images for one SAP code of a PG ID only and
   leave **Source** empty on the rows of the other SAP codes of that PG ID.
   They get the same images under their own SAP code (`17206778_d1` becomes
   `17206767_d1`), and their **Result** says "from PG_…; copied after
   conversion": only the pictures themselves land in `2_Image_Downloads`
   (once, however many variants there are), and **Convert images** copies
   each finished .jpg to the variants. The status line shows them as
   "To convert: 4 (+132 variants)". Save and close the list in Excel
   (in a Teams folder Excel locks it), then click **Download & rename**.
   Every image lands in `2_Image_Downloads` under its SAP name, and the
   **Result** column says per row what happened.

   The extension comes from the file itself, not from the list: a PNG listed
   as `17974475_d1.jpg` becomes `17974475_d1.png`, so the next step converts
   it properly (white background) instead of passing it on as a fake .jpg.
   A download that is not an image (an error page, a PDF) is not placed.
   Links from webshops with `/media/catalog/product/cache/<code>/` in them
   point to a resized copy; the tool fetches the full-size original instead
   (Result: "original instead of cache"), and falls back to the link itself
   if there is no original. Other links, including anything after a `?`, are
   used exactly as pasted.

   **Websites that refuse the tool.** Some websites (ansell.com) refuse
   automatic downloads, and block a whole network for hours when asked too
   much at once. The tool therefore waits 2 seconds between two requests to
   the same website and, after three refusals in a row, does not try that
   website's other rows this round. The refused links go into a **Refused
   links** sheet of the list, one row per picture with the name to save it
   as. Open the links one at a time in your browser, save each picture in
   `0_Supplier_Downloads` under that name (any extension) and click
   **Download & rename** again: the tool uses your files instead of the
   links, for every row with that link and for the variants. The sheet goes
   away when nothing is refused any more.
   Nothing in `2_Image_Downloads` is overwritten; a SAP name that is already
   there is skipped, and so is one already converted or zipped
   (`1_Converted_images`, `5_Uploaded`), so a list that was not emptied does
   not download everything again. To replace such an image on purpose,
   delete its .jpg there first. Supplier files whose rows all succeeded move
   to `0_Supplier_Downloads\DONE`.
   **When the round is finished**, close the list and click **Archive list**:
   a copy with the Result column goes to `0_Supplier_Downloads\Lists`
   (`Rename_list_2026-10-22_1430.xlsx`) and the Images and PDF sheets are
   empty again, with their dropdowns and the DOC name formula.
   Skip this step when your images already have SAP names. **Convert**
   warns when images in `2_Image_Downloads` have no SAP name, because they
   would reach STEP under that name.

   **Documents** (safety data sheets, technical sheets, ...) go on the
   **PDF** sheet of the same list, as on the 'Create DOC name' sheet of the
   old `Supplier downloader.xlsm`: **SAP Code** and **PG ID** as on the
   Images sheet, with the same fill down for variants, **Type** (the STEP code: DOC Declaration
   Of Conformity, EPD Environmental Product Declaration, FC Food Contact,
   FNIS Food Nutritional Info Sheet, GWP Global Warming Potential, GTC
   Green Tree Certificate, IFU
   Instruction for Use, PEF Product Environmental Footprint, SVHC REACH
   Declaration for SVHC, SDS Safety Data Sheet, SC Size Charts, TS Technical
   Sheet) and
   **Language** (ENBX, FRBX, NLBX) from a dropdown, the
   upload date as **Year**, **Month** and **Day**, and the **URL** (or the
   name of a PDF in `0_Supplier_Downloads`). **DOC name** shows the name the
   file will get, e.g. `SDS_NLBX_14731396_2026-10-21.pdf`; month and day
   always get two digits. Click **Download PDFs**: the files land in the
   `PDF` folder next to `Images` (`Assets_downloads\PDF`), in the folder of
   their type and language, e.g. `PDF\Safety Data Sheet\NL`; the Result
   column says which. Every person's PDF folder already has that structure;
   a type or language folder that is missing is made. A download that is
   not a PDF is not placed, and a name that is already there, or already in
   the `DONE` folder next to it, is skipped.
   PDFs do not change the colour of step 2, which stays about the images.

   Under the PDF buttons, choose what the names are for. **STEP upload**
   gives the full name above. **RPA transfer** is for when you drag the
   files to the SharePoint folder of the robot: the file gets only its SAP
   code, `14731396.pdf`, in the same type and language folder. With RPA
   transfer, files with a full STEP name that are already in the PDF folder
   are renamed to their SAP code too (as `Rename-PdfToSapCode.ps1` did); a
   SAP code that is already there is not overwritten. The tool remembers
   your choice. Either way, every language folder gets an empty `DONE`
   folder, for the files you have uploaded or transferred.

   To import STEP-named PDFs into STEP in one go, click **Make PDF zips**
   (only with STEP upload chosen). It goes through the whole `PDF` folder and
   bundles every PDF with a full STEP name that is not in a `DONE` folder
   yet into zip files of at most 400, in `PDF\ZIP`, named
   `PDF_<person>_part1_of_2_<date>_<time>.zip`. Each zipped PDF then moves to the
   `DONE` folder next to it (`PDF\Safety Data Sheet\NL\DONE`); an older file
   with the same name there is replaced. PDFs without a STEP name are left
   where they are and listed in the messages. After uploading, tick the PDF
   zips in step 5, like the image zips; they move to `PDF\ZIP\DONE`.
   A list made by an older version is updated by itself: its `List` sheet
   becomes `Images` and the `PDF` sheet is added.
3. **Convert images.** Put the downloaded images in `2_Image_Downloads`, then
   click **Convert images**. Everything becomes a .jpg with a white
   background. An image larger than 3000 px on its longest side (the Asset
   Guidelines' maximum) is scaled down to 3000 px, keeping its proportions;
   smaller images keep their size. It reads .png, .webp, .avif, .tif/.tiff, .gif, .bmp,
   .heic/.heif, .psd (Photoshop: the merged image, 8 bit per channel) and
   .jpg; of an animated GIF or a multi-page TIFF only the
   first image is used. The originals move to `4_Converted_Done` as a backup, and an
   Excel report is made. Click **Open report** to see per SAP code which
   images are missing (in red).

   Every converted image is also checked against the Lyreco Asset
   Guidelines: 1500 to 3000 px on the longest side, at least 300 dpi, the product
   filling at least 90% of the picture, a real JPEG, and a name like
   `123456.jpg` or `123456_d1.jpg`. These are notes for information, not a
   block: nothing is changed or held back, and the images are zipped as
   usual. The notes are shown in the messages and in a message at the end. The report's **Warnings** sheet
   lists every problem of the round: one row per file, one column per kind
   of check (missing images too), and the **Guidelines** sheet has the measurements of every image. On a background that is not white the product size
   cannot be measured, so those images say "check by eye". dpi is judged
   only when the file contains one; otherwise the report says "unknown". The
   tool never writes 300 dpi into a file, since that number does not change
   the pixels. The guide's CMYK
   rule is not checked: converting to JPG always gives RGB, which is what
   the webshop uses.
4. **Make zip files.** Click **Make zip files**. The images are bundled into
   zip files of at most 400, in `3_ZIP_uploads_STEP`, and moved to the
   `5_Uploaded` archive. The zips are named
   `Converted_images_<person>_part1_of_2_<date>_<time>.zip`: the date and
   time at the end keep every round's zips apart, so a new zip never
   overwrites an older one, in `DONE` neither. Click **Open zip folder** and upload the zips to STEP.
5. **After uploading.** Every zip still waiting in `3_ZIP_uploads_STEP` or
   `PDF\ZIP` has its own tick box. Tick the zips you have uploaded (or click
   **Tick all**), then click **Move ticked zips to DONE**. They move to the
   `DONE` folder next to them (`3_ZIP_uploads_STEP\DONE` or `PDF\ZIP\DONE`),
   so only zips that still need uploading remain.

### Options

- **Keep originals in 2_Image_Downloads:** converts, but leaves the original
  files where they are.
- **Delete old zip files first:** removes zip files from an earlier round that
  are still in `3_ZIP_uploads_STEP` before making new ones.

### Clean up

The backup and DONE folders are never emptied by the tool itself, so they
keep growing. When you decide you no longer need what is in them, tick them
in **Clean up** at the bottom of the window. Images and PDFs are separate
processes, so each has its own button: **Empty ticked image folders** and
**Empty ticked PDF folders**; a button only empties the ticked folders of its
own group. Each folder shows how many files it holds and how much space they
take.

- **Images:** `4_Converted_Done` (the originals after converting),
  `5_Uploaded` (the archive of zipped images; the report's count of images
  uploaded earlier then starts again from zero), `3_ZIP_uploads_STEP\DONE`
  (uploaded image zips) and the supplier images in `0_Supplier_Downloads\DONE`.
- **PDF:** `PDF\…\DONE` (the DONE folders in every language folder),
  `PDF\ZIP\DONE` (uploaded PDF zips) and the supplier PDFs in
  `0_Supplier_Downloads\DONE`.

`0_Supplier_Downloads\DONE` holds the supplier originals of both processes:
the images button deletes everything in it except the .pdf files, the PDF
button only the .pdf files.

The tool asks for confirmation first. Everything in the ticked folders is
deleted for good, not moved to the Recycle Bin of this computer; the folders
themselves stay. In a synced Teams folder, SharePoint's recycle bin still
keeps the files for a while.

### Good to know

- The program only works inside the folder you chose. It never touches
  anyone else's files.
- Nothing is deleted without a backup: originals go to `4_Converted_Done`.
  Only **Clean up** deletes, and only the folders you tick.
  No backup zip is made any more (up to 1.6 one was made before every
  conversion); older `Images_backup_….zip` files can be deleted.
- A file that cannot be converted stays in `2_Image_Downloads`, and the
  messages at the bottom say why.
- If the folder you pick has no image folders yet, the program offers to
  create them.

## For whoever maintains it

| File | What it does |
|---|---|
| `app.py` | The window. Runs the work in a background thread. |
| `supplier_files.py` | Step 2: download and rename from `Rename_list.xlsx`. Replaces `RENAME.xlsm` and `Supplier downloader.xlsm`. Also the layout of the list. |
| `supplier_pdfs.py` | Step 2, PDF sheet: download supplier documents and give them their STEP name. Replaces 'Create DOC name' in `Supplier downloader.xlsm`. |
| `image_convert.py` | Conversion rules, ported from `convert_to_jpg.py`. |
| `sap_code_report.py` | The Excel report, ported from the template's `sap_code_report.py`. |
| `asset_guidelines.py` | The check against the Lyreco Asset Guidelines; only reports. |
| `cleanup.py` | Clean up: empties the backup and DONE folders the user ticks. |
| `zip_batches.py` | Zipping and moving to DONE, ported from `ZIP_file_400.py`; also the PDF zips. |
| `folders.py` | The folder layout, and finding it from whatever folder was picked. |
| `lyreco_theme.py` | Lyreco colours and fonts, from STEP Content Studio. |
| `assets/` | The white Lyreco logo in the window's header; the spec packs it into the exe. |
| `version.py` | The version number, in one place. |

The rules are the same as in the scripts of the `new-person` template. A
change to one belongs in the other too, or the two will drift apart.

- **Run from source:** double-click `start_tool.bat`. This needs Python with
  `pillow`, `pillow-heif` and `openpyxl`.
- **Test from source:** `py app.py --self-test result.txt` runs the same
  self-test as the build (rename list, PDFs, variants, every image format,
  report, zips) and writes **PASS** or **FAIL** to `result.txt`. Without
  `pillow-heif` it says FAIL because of HEIC alone; the Python of the build
  environment (`%LOCALAPPDATA%\ImageConverterSTEP-build\.venv\Scripts\python.exe`)
  has everything. When the tool learns something new, add a case to
  `self_test()` in `app.py`.
- **Build the exe:** double-click `build_exe.bat`. It sets up a clean build
  environment in `%LOCALAPPDATA%\ImageConverterSTEP-build` (outside OneDrive
  on purpose), builds `dist\Assets_Converter_for_STEP_v<version>.exe` (the
  version from `version.py`), and then runs a self-test that converts one
  image of every format. The build is good when the self-test says **PASS**.
  Earlier versions in `dist\` stay as they are.
- **Release a change:** raise `APP_VERSION` in `version.py`, add a line to the
  history below, rebuild, and share the new exe. Then update the user manual
  (below).
- **User manual:** `manual\make_manual.py` writes the Dutch and English PDF
  manual, with bookmarks per chapter, and a one-page quick guide in both
  languages (`Snelstart_…_NL.pdf`, `Quick_guide_…_EN.pdf`): one round in five
  steps, the Excel list and the common messages, to keep next to the
  keyboard. The script warns when a quick guide runs over one page; shorten
  its text then. Double-click `manual\make_manual.bat`:
  it writes the PDFs to the `manual` folder itself. Read them through, then
  copy them to `___TOOLS\Assets Converter for STEP`, next to the exe, for
  the users yourself. The version
  number comes from `version.py`; the text is in the script, so change it there
  when the tool changes.
- **Screenshots:** `py manual\make_screenshots.py` (the system Python, which
  has pywin32; Excel must be installed) runs a demo round for a made-up
  "Jan Peeters" and writes `manual\app.png` and the screenshots in
  `manual\shots` (the tool, Excel, Explorer, message boxes). The tool, Excel
  and Explorer appear on screen for a minute: do not touch the mouse or
  keyboard meanwhile. Run it when the window changes, then make the manual
  and the presentation (`py manual\one_pager\make_presentation_pptx.py`)
  again.

Each user's last-used folder is stored in
`%APPDATA%\ImageConverterSTEP\settings.json`, not next to the exe, so the exe
can sit in a shared folder. That folder, the build folder and some temp
names keep the tool's first name, Image Converter: renaming the settings
folder would make every colleague pick their folder again.

## Version history

- **1.9.9** (2026-12-02): zip names end with the date and time of the round
  (`Converted_images_<person>_part1_of_1_2026-12-02_143005.zip`, PDF zips
  likewise). Every round used to get the same names, so a new round
  overwrote a zip still waiting for upload, and moving a zip to `DONE`
  overwrote the earlier upload with that name. Moving to `DONE` now never
  overwrites: a zip whose name is already there (from before 1.9.9) gets
  `_2`.
- **1.9.8** (2026-11-19): **Download PDFs** asks the website for the
  language of each row (NLBX Dutch, FRBX French, ENBX English), as a browser
  does. exacompta.com ignores the language in its links and gave every
  technical sheet in French; the NL, FR and EN files were three copies of
  the French one. A link on rows of several languages is now downloaded
  once per language. Not every website can be asked (some keep the
  language in a cookie), so the tool also checks afterwards: when the
  document of one SAP code and type is the same file in two languages (same
  size, and same title when both have one), its Result turns yellow with
  **Check the language: same file as FRBX**. The file is placed all the
  same; open it and check.
- **1.9.7** (2026-11-19): pictures you already have under the supplier's
  name can be in `2_Image_Downloads` too, not only in
  `0_Supplier_Downloads`: with that name in **Source** they get their SAP
  name, also when only the extension differs (`.png` listed, `.jpg`
  saved). The supplier's file then goes to `0_Supplier_Downloads\DONE`,
  or back to `0_Supplier_Downloads` when a row with it failed, so it is
  never converted under its own name. A row whose Source already has its
  SAP name gets **OK**. **Convert** asks before converting images without
  a SAP name. Before, such rows got "Not found in 0_Supplier_Downloads" and
  the pictures went to STEP as `h-Green 12924.jpg`.
- **1.9.6** (2026-11-10): PNGs with very large hidden metadata now convert.
  Ansell PNGs made from layered TIFFs carry the Photoshop layers as text
  (up to 36 MB for a small picture); the image library refused more than
  1 MB and the files stayed in `2_Image_Downloads` with "Decompressed data
  too large". The metadata is still not copied into the JPEG.
- **1.9.5** (2026-11-05): the refused links go into a **Refused links**
  sheet of `Rename_list.xlsx` instead of `Refused_links.html` (an old page
  is removed): per picture the name to save it as, the other names that get
  it, the link and a **Saved** column to tick, which is kept in the next
  round. After Download & rename a message points to the sheet and offers
  to open the list. The sheet goes when nothing is refused any more, and on
  Archive list.
- **1.9.4** (2026-11-05): a picture saved by hand for a refused link now
  serves every row with that link, also rows of other SAP codes without a
  PG ID (two SAP codes with the same picture). In 1.9.2 each of those rows
  looked only for its own name and asked the website again.
- **1.9.3** (2026-11-05): a file whose full path is too long for Windows
  (over 259 characters; long paths are off on Lyreco laptops) now gets
  **Failed: path too long for Windows; give the file a shorter name**
  instead of "not an image" or "not found". In a deep Teams folder that
  happens with a supplier file name of more than about 95 characters.
- **1.9.2** (2026-11-05): when a website refuses links (HTTP 403 or 429),
  **Download & rename** writes `Refused_links.html` in
  `0_Supplier_Downloads`, with each refused link and the name to save its
  picture as, and offers to open it. A picture saved there under that name
  (any extension) is used instead of the link in the next round, also for
  the variants, without asking the website again. The page is removed when
  nothing is refused any more.
- **1.9.1** (2026-11-05): downloads are gentler on supplier websites. The
  tool waits 2 seconds between two requests to the same website, and after
  three refusals in a row (HTTP 403, or at once on HTTP 429) it does not try
  that website's other rows this round; they get **Download failed: the
  website blocks downloads for now; try again later**, and the log says what
  to do. Asking ansell.com for a whole list at full speed had its bot
  protection block the Lyreco network for hours, browsers included.
- **1.9** (2026-10-28): **Download & rename** writes the name each row got
  in an empty **New name** cell, as the .jpg it becomes after conversion (a
  variant row gets all its names, `20570128.jpg, 20570128_d1.jpg`), so the
  list shows what every file is called. A New name typed in is never
  replaced.
- **1.8** (2026-10-22): the tool is now called **Assets Converter for STEP**
  (it does documents too, not only images); the exe, manual, quick guide,
  one-pager and presentation carry the new name. The Lyreco logo is in the
  top left of the window, the name centred between logo and version. PDF
  names for STEP upload or for RPA transfer, chosen
  in step 2. RPA transfer names the documents by SAP code only
  (`14731396.pdf`, in the same type and language folder) and renames full
  STEP names already in the PDF folder, replacing `Rename-PdfToSapCode.ps1`.
  Every language folder under `PDF` gets a `DONE` folder. New button **Make
  PDF zips**: all STEP-named PDFs into zips of at most 400 in `PDF\ZIP`, each
  file to the `DONE` folder next to it; step 5 lists the PDF zips too and
  moves them to `PDF\ZIP\DONE`. New **Clean up** at the bottom of the window:
  empty `4_Converted_Done`, `5_Uploaded` and the DONE folders in `Images` and
  `PDF`, each ticked separately, with one button for images and one for PDFs,
  to free space. New button **Archive list**: a copy of the list with its
  results to `0_Supplier_Downloads\Lists`, and an empty list for the next
  round. Images already in `1_Converted_images` or `5_Uploaded` and PDFs
  already in `DONE` are skipped instead of downloaded again.
- **1.7.2** (2026-10-21): fill down works as in Excel: a variant gets the
  source rows of its PG ID just above it, so a block of NL documents with
  its variants, then a block of FR documents with the same variants, gives
  each variant one NL and one FR document (before, the first block got all
  of them and the others said "repeated row"). A variant above all source
  rows still gets everything. Result says where a copy comes from in one
  short line: "OK (PDF\Technical Sheet\FR; from 20570139, PG_23029680)".
- **1.7.1** (2026-10-21): images larger than 3000 px on their longest side
  are scaled down to 3000 px during conversion, instead of only being
  reported. A .jpg that is too large is re-encoded instead of copied.
- **1.7** (2026-10-21): converts Photoshop files (.psd, from their merged
  image). New column **Image number** on the Images sheet: with the SAP Code
  it makes the name (0 -> `14731396`, 1 -> `14731396_d1`), so New name can
  stay empty. Lists from 1.6 get the column by themselves. Variants are no
  longer copied into `2_Image_Downloads` as originals (30 variants of a 45 MB
  PSD took 1.3 GB); the converted .jpg is copied to them instead. No backup
  zip is made before converting any more.
- **1.6** (2026-10-21): supplier PDFs. A new PDF sheet in `Rename_list.xlsx`
  (as 'Create DOC name' in `Supplier downloader.xlsm`) and a **Download
  PDFs** button in step 2; the files land in `Assets_downloads\PDF\<type>\<EN, FR or NL>`
  as `TYPE_LANGUAGE_SAP_YYYY-MM-DD.pdf`. SAP Code and PG ID columns in front
  of both sheets: a variant without source gets the images and documents of
  its PG ID under its own SAP code (fill down). The list's `List` sheet is
  now called `Images`; older lists are updated by themselves.
- **1.5.2** (2026-10-21): steps 2 and 3 turn orange with a count such as
  "84/87" when only part of the rows or files succeeded, instead of staying
  blue. A dpi above 300 (such as 350) is no longer reported as a problem;
  only a dpi below 300 is.
- **1.5.1** (2026-10-21): a URL that answers with an HTTP error is tried once
  more with Windows' own download function, as the old Supplier downloader
  macro did. Sites with bot protection, such as ansell.com, refused the tool
  with HTTP 403.
- **1.5** (2026-10-20): a step's title turns green with a tick once it has
  been carried out, and the steps after it turn blue again. Step 5 only turns
  green when every zip has been moved to DONE.
- **1.4.1** (2026-10-20): the steps scroll when the screen is too short for
  all five. Since 1.4 the buttons of step 5 (Move ticked zips to DONE, Tick
  all) and the messages fell off the bottom on laptop screens.
- **1.4** (2026-10-15): new step 2, Download & rename. Downloads or renames
  supplier images to SAP names from one list in the new folder
  `0_Supplier_Downloads`, and gives each file the extension of its real
  format. Webshop cache links are replaced by the full-size original. The other steps move up one number.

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
#   A s s e t s - C o n v e r t e r - f o r - S T E P 
 
 