# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

Assets Converter for STEP: a Windows Tkinter app, shipped as a single PyInstaller exe, that Lyreco content colleagues (non-technical) use to prepare product images and supplier PDFs for upload to STEP. It replaces three Python scripts in the `new-person` template (`convert_to_jpg.py`, `sap_code_report.py`, `ZIP_file_400.py`) and two Excel macros (`RENAME.xlsm`, `Supplier downloader.xlsm`, kept untracked in the repo root for reference). README.md is both the user guide and the maintainer guide.

## Commands

- **Run from source:** `py app.py` (or `start_tool.bat`). Needs `pillow>=11.3`, `pillow-heif`, `openpyxl`.
- **Self-test (the only automated test):** `py app.py --self-test result.txt`, then read `result.txt` (first line `PASS` or `FAIL`). It builds a temp person folder and runs the whole pipeline end to end: rename list with variants, PDF sheet, conversion of every format, report, zips. There is no pytest suite; when behaviour changes, extend `self_test()` in [app.py](app.py) with the new case and its expected counts. Without `pillow-heif` installed it reports `FAIL` on HEIC alone; the build venv's Python (`%LOCALAPPDATA%\ImageConverterSTEP-build\.venv\Scripts\python.exe`) has every dependency.
- **Build the exe:** `build_exe.bat`. Uses a venv in `%LOCALAPPDATA%\ImageConverterSTEP-build` (deliberately outside OneDrive), writes `dist\Assets_Converter_for_STEP_v<version>.exe`, and runs the self-test on the built exe (a failing self-test fails the build). Colleagues get that versioned exe; older ones in `dist\` are kept.
- **User manual:** `manual\make_manual.bat` (adds `reportlab` to the build venv) runs [manual/make_manual.py](manual/make_manual.py), which writes the Dutch and English manual PDFs plus a one-page quick guide per language (it warns if a quick guide exceeds one page) to the `manual` folder itself. Never write them to the users' Teams folder (`PRODUCT CONTENT\___TOOLS\Assets Converter for STEP`, where the exe and the manuals sit side by side): the maintainer copies them there by hand. The manual text lives in that script; `manual\app.png` is the window screenshot.
- **Screenshots:** `py manual\make_screenshots.py` (system Python: needs pywin32 and Excel) runs a demo round in a temp "Jan Peeters" folder and writes `manual\app.png` and `manual\shots\*.png`, used by the manual and the presentation (`manual/one_pager/make_presentation_pptx.py`, which also makes the decks; the one-pager PDF is printed from its HTML with Edge headless). It drives the real window, Excel and Explorer on screen. Explorer is opened with `/n` (else Windows 11 adds a tab to one of the user's windows) and only its file list is kept, since its title shows the real path.
- **Name:** the tool is "Assets Converter for STEP" (`APP_NAME`); the repo folder, the settings folder `ImageConverterSTEP` and the build venv keep the old name on purpose (renaming the settings folder loses every user's last folder).

## Releasing a change

1. Raise `APP_VERSION` in [version.py](version.py) (the only place the number lives; spec, exe name and window read it. The manuals and quick guides carry no version number on purpose, and name the exe `Assets_Converter_for_STEP_v….exe`).
2. Add an entry at the top of "Version history" in README.md, and update the user-facing README sections that the change affects.
3. Update the manual text in `manual/make_manual.py` if users see the change.
4. Commit messages follow the style `Short description (version X.Y.Z)`.

Rules shared with the `new-person` template scripts (conversion, report, zipping) must stay in sync with them; a change to one belongs in the other too.

## Architecture

- **[app.py](app.py)** is the window and the only module that touches Tk. Each step's work runs in a background thread; all messages go through a `queue.Queue` that the Tk main loop drains, because Tk is not thread-safe. Every worker module takes a `log=print` callable instead of printing or touching the UI, so modules stay usable from the self-test and from scripts. Per-user settings (last folder) live in `%APPDATA%\ImageConverterSTEP\settings.json`, not next to the exe, because the exe sits in shared folders.
- **[folders.py](folders.py)** is the single source of the folder layout (`<Person>/Assets_downloads/Images/0_Supplier_Downloads[/DONE, /Lists]`, `2_Image_Downloads`, `1_Converted_images`, `3_ZIP_uploads_STEP[/DONE]`, `4_Converted_Done`, `5_Uploaded`, plus `Assets_downloads/PDF/<type>/<EN|FR|NL>[/DONE]` and `PDF/ZIP[/DONE]`). Every module gets a `Folders` object; never build these paths by hand. The user may pick either the person folder or the Images folder.
- **Pipeline (steps 2 to 5 in the UI):**
  - [supplier_files.py](supplier_files.py): reads `Rename_list.xlsx` (sheets `Images`, `PDF`, `How to`), downloads or copies sources into `2_Image_Downloads` under SAP names, writes a per-row Result back into the workbook. Also owns the list's layout and silently upgrades lists made by older versions (`_upgrade_*`); any column change needs such an upgrade path. The extension always comes from the file's real format, never the list or URL.
  - [supplier_pdfs.py](supplier_pdfs.py): the PDF sheet; names files `TYPE_LANG_SAP_YYYY-MM-DD.pdf` into `PDF/<type name>/<EN|FR|NL>`.
  - [image_convert.py](image_convert.py): everything to white-background RGB JPEG, scales down above 3000 px, moves originals to `4_Converted_Done`.
  - [asset_guidelines.py](asset_guidelines.py): checks converted images against the Lyreco Asset Guidelines. It only reports; it never modifies files.
  - [sap_code_report.py](sap_code_report.py): the Excel report (overview, matrix, Warnings, Guidelines sheets).
  - [zip_batches.py](zip_batches.py): zips of at most 400 into `3_ZIP_uploads_STEP`, archives to `5_Uploaded`, moves uploaded zips to `DONE`.
- **Variants (PG ID fill down)** span three modules: `supplier_files.fill_down()` assigns source rows to variant SAP codes of the same PG ID (Excel-style: a variant takes the block of source rows just above it). Images for variants are *not* copied at download time; they are recorded in `0_Supplier_Downloads/variants_pending.json` (`add_variants`) and `image_convert.copy_variants()` copies the converted .jpg to each variant after conversion. PDFs for variants are copied directly.
- **Downloads and bot protection:** `supplier_files.download()` (shared with the PDF sheet) waits `PAUSE` seconds between requests to one host and stops asking a host after `REFUSALS_TO_STOP` 403s in a row (or one 429) for the round (`start_round()` resets). In November 2026 a full-speed list made ansell.com's Imperva block the whole Lyreco network for hours. Never add ways around such protection (headless browsers, reused captcha cookies, proxies); the way out is by hand: refused links go to the list's `Refused links` sheet (`write_refused_sheet`), and a file the user saves in `0_Supplier_Downloads` under one of a link's names replaces that link for every row with it (`by_hand_for` in `prepare`). Long paths are off on Lyreco laptops, so paths over `MAX_PATH` get a clear Result instead of "not found".
- **Safety invariants:** the tool works only inside the chosen folder; nothing in `2_Image_Downloads` or the PDF folders is overwritten (existing names are skipped, as are images already in `1_Converted_images`/`5_Uploaded` and PDFs already in their `DONE`, so a list left filled in is not processed twice); originals are always moved to a backup folder rather than deleted. The one exception is [cleanup.py](cleanup.py), which empties backup and DONE folders only on the user's explicit choice, per folder, after a confirmation; images and PDFs have separate buttons, and `0_Supplier_Downloads/DONE` is split between them by extension.
- **[lyreco_theme.py](lyreco_theme.py)**: colours and fonts, shared with STEP Content Studio. The header logo is `assets/lyreco_logo_negative.png`, packed by the spec's `datas` and found through `sys._MEIPASS` in the exe; without it the window still works.
- **[Assets_Converter_for_STEP.spec](Assets_Converter_for_STEP.spec)**: one-file windowed build; excludes numpy/pandas/matplotlib/scipy. A missing Pillow plugin (AVIF, HEIC) only shows up at runtime, which is why the built exe is self-tested.

## Style

User-facing text (messages, README, Result column, manual) is plain, short English (Dutch too in the manual) for non-technical colleagues. Code comments and docstrings explain *why* (a past bug, a site's behaviour, an old macro's rule); keep that density when editing.
