"""
Turns supplier images into files with SAP names in 2_Image_Downloads/, from
one Excel list: 0_Supplier_Downloads/Rename_list.xlsx.

Replaces two Excel macros: RENAME.xlsm (old name -> new name, with the path
pasted in by hand) and Supplier downloader.xlsm (URL -> name). Each row of
the list has

  SAP Code  the SAP code the image is for
  PG ID     the product group of variants, if any
  Source    a URL, or the name of a file in 0_Supplier_Downloads/
  New name  empty (the SAP code), an ending such as _d1, or a full name
            such as 14731396_d1.jpg; an empty one is filled in by the tool
            with the name it used
  Result    filled in by the tool

One source may appear on several rows: a supplier often uses one picture for
several SAP codes. Local files are therefore copied, not moved, and a URL
that appears more than once is downloaded only once.

Variants share their pictures. A row with a SAP Code and a PG ID but no
Source gets every image of the rows of that PG ID that have one, under its
own SAP code: 17206778_d1 becomes 17206767_d1 (fill down). Only names that
start with a SAP code can be passed on like that. The variants are not
copied into 2_Image_Downloads: only the picture itself goes there, and the
conversion copies the finished .jpg to each variant (see image_convert).

THE EXTENSION ALWAYS COMES FROM THE FILE ITSELF, never from the list or the
URL. Only the stem of "New name" is used. A PNG listed as 17974475_d1.jpg
becomes 17974475_d1.png. This matters for the next step: conversion copies a
.jpg as it is, so a PNG named .jpg would skip the white background and only
show up later as "not a real JPEG". A download that is not an image at all
(an HTML error page, a PDF) is not placed.

A Magento cache URL (…/media/catalog/product/cache/<code>/…) is a resized
copy, so the original without the cache part is tried first; only when that
fails is the URL from the list used. Other URLs, including anything after a
"?", are used exactly as listed: what such parameters do differs per site.

A URL that answers with an HTTP error is tried once more with Windows' own
download function, as the old Supplier downloader macro did: some sites'
bot protection refuses Python but not Windows.

Nothing in 2_Image_Downloads/ is overwritten: a SAP name that is already
there, with any image extension, is skipped. So is one already converted
(1_Converted_images/) or zipped (5_Uploaded/): a list that was not emptied
after its round would otherwise download, convert and zip it all again.
Supplier files whose rows all succeeded move to 0_Supplier_Downloads/DONE/
afterwards.

archive_list() ends a round: a copy of the filled-in list, Result column
and all, goes to 0_Supplier_Downloads/Lists/ and the list is emptied.
"""

import re
import shutil
import socket
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

import asset_guidelines as ag
# Importing image_convert also registers the AVIF and HEIC readers with Pillow.
from image_convert import IMAGE_EXTS, add_variants, unique_target
from PIL import Image

LIST_NAME = "Rename_list.xlsx"
IMAGES_SHEET = "Images"
OLD_IMAGES_SHEET = "List"     # its name up to version 1.5
PDF_SHEET = "PDF"
HOWTO_SHEET = "How to"
# SAP Code and PG ID first, so both columns of a STEP export can be pasted in
# one go. Columns are found by their header, so an older list with Source in
# column A is still read (and upgraded when it can be saved).
HEADERS = ["SAP Code", "PG ID", "Image number", "Source", "New name", "Result"]
IMAGES_WIDTHS = [14, 16, 14, 90, 22, 45]
OLD_HEADERS = ["Source", "New name", "Result"]   # up to version 1.5

# The PDF sheet, as on 'Create DOC name' in Supplier downloader.xlsm, with
# SAP Code and PG ID in front as on the Images sheet. The tool builds the
# name itself; the formula in DOC name only shows it while filling in.
PDF_HEADERS = ["SAP Code", "PG ID", "Type", "Language", "Year", "Month", "Day", "URL",
               "DOC name", "Result"]
OLD_PDF_HEADERS = ["Type", "Language", "SAP", "Year", "Month", "Day", "URL", "DOC name", "Result"]
# The STEP naming convention for documents: code -> what the document is.
PDF_TYPE_NAMES = {
    "DOC": "Declaration Of Conformity (EC attest)",
    "EPD": "Environmental Product Declaration",
    "FC": "Food Contact",
    "FNIS": "Food Nutritional Info Sheet",
    "GWP": "Global Warming Potential",
    "GTC": "Green Tree Certificate",
    "IFU": "Instruction for Use",
    "PEF": "Product Environmental Footprint",
    "SVHC": "REACH Declaration for SVHC",
    "SDS": "Safety Data Sheet",
    "SC": "Size Charts",
    "TS": "Technical Sheet",
}
PDF_TYPES = list(PDF_TYPE_NAMES)
PDF_LANGUAGES = ["ENBX", "FRBX", "NLBX"]
# Every person's Assets_downloads/PDF has a folder per type with EN, FR and
# NL in it. The names are those folders' names, which do not always match
# the descriptions above ("Size Chart", "Reach SVHC").
PDF_FOLDERS = {
    "DOC": "Declaration Of Conformity",
    "EPD": "Environmental Product Declaration",
    "FC": "Food Contact",
    "FNIS": "Food Nutrition Info Sheet",
    "GWP": "Global Warming Potential",
    "GTC": "Green Tree Certificate",
    "IFU": "Instruction for Use",
    "PEF": "Product Environmental Footprint",
    "SVHC": "Reach SVHC",
    "SDS": "Safety Data Sheet",
    "SC": "Size Chart",
    "TS": "Technical Sheet",
}


PDF_RESULT_COLUMN = PDF_HEADERS.index("Result") + 1
# Rows that get the name formula and the dropdowns. Enough for a round; a
# longer list still works, it only lacks the preview in DOC name.
PDF_FORM_ROWS = 500


def pdf_folder(pdfs_dir, doc_type, language):
    """Where a document goes: PDF/<type folder>/<EN, FR or NL>."""
    return pdfs_dir / PDF_FOLDERS[doc_type] / language[:2]

# The real format, as Pillow reports it, and the extension it gets. Only
# formats the conversion step can read; anything else is refused here
# rather than failing one step later.
FORMAT_EXTS = {
    "JPEG": ".jpg",
    "MPO": ".jpg",       # a JPEG from a camera, with an extra preview inside
    "PNG": ".png",
    "WEBP": ".webp",
    "GIF": ".gif",
    "BMP": ".bmp",
    "TIFF": ".tif",
    "AVIF": ".avif",
    "HEIF": ".heic",
    "PSD": ".psd",       # Photoshop; converted from its merged image
}

# Many webshops refuse Python's default user agent with a 403.
USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
TIMEOUT = 30


def accept_language(language):
    """The Accept-Language header for a PDF row's Language (NLBX -> Dutch).
    exacompta.com builds its product sheet PDFs on request and ignores the
    language in the URL (/nl/product/45313D/pdf): without this header every
    one came back in French, the site's default (November 2026). A browser
    sends it always, which is why the links looked right by hand."""
    lang = language[:2].lower() if language else ""
    if not lang.isalpha():
        return None
    return f"{lang}-BE,{lang};q=0.9" if lang in ("nl", "fr") else f"{lang}-GB,{lang};q=0.9"


# Seconds between two requests to the same website. Without a pause a list of
# 50 rows fires about 100 requests in a minute (a refused one is tried twice,
# see download_with_windows), and in November 2026 ansell.com's bot
# protection (Imperva) then blocked the whole Lyreco network for hours,
# browsers included.
PAUSE = 2.0
# After this many refusals in a row (HTTP 403) from one website, its other
# rows are not tried this round: every further request only makes a block
# last longer. One 403 can be a single protected file, so not after the first.
REFUSALS_TO_STOP = 3
BLOCKED = "the website blocks downloads for now; try again later"

_last_request = {}   # host -> time.monotonic() of the last request to it
_refusals = {}       # host -> refusals in a row
_blocked = set()     # hosts that stopped answering this round


def start_round():
    """Forgets which websites blocked the previous round: a block is
    temporary, so each click on a download button tries again."""
    _refusals.clear()
    _blocked.clear()


def blocked_hosts():
    return sorted(_blocked)


def log_blocked(log):
    """Explains a block once, after the round, instead of on every row."""
    for host in blocked_hosts():
        log(f"NOTE: {host} refused the downloads, so its other rows were not tried. "
            "Websites do this when many files are asked in a short time; it usually "
            "passes after a few hours. Open one link in your browser: when it shows the "
            "picture again, click the download button again (what is done is skipped).")


# Windows refuses a path of 260 characters or more unless long paths are
# switched on, which they are not on Lyreco laptops (checked November 2026).
# Without this check such a file showed as "not an image" or "not found". A
# deep Teams person folder leaves about 95 characters for a supplier's name.
MAX_PATH = 259
NAME_TOO_LONG = "path too long for Windows; give the file a shorter name"
FOLDER_TOO_LONG = "path too long for Windows; use a folder with a shorter path"


def too_long(path):
    return sys.platform == "win32" and len(str(Path(path).absolute())) > MAX_PATH


def log_too_long(log, label, path, advice):
    log(f"ERROR {label}: {path.name} - its full path has {len(str(path.absolute()))} characters, "
        f"Windows allows {MAX_PATH}; {advice}")


# The sheet of the list with the links a website refused, for saving the
# pictures by hand. 1.9.2 wrote an HTML page instead; a sheet keeps the work
# with the list, and a Saved column survives the next round. Removed when
# nothing is refused any more, and by Archive list.
REFUSED_SHEET = "Refused links"
OLD_REFUSED_PAGE = "Refused_links.html"
REFUSED_HEADERS = ["Save as", "Also used for (no extra file needed)", "Link", "Saved"]


def is_refusal(error):
    return error in ("HTTP 403", "HTTP 429", BLOCKED)


def write_refused_sheet(path, refused, log=print):
    """Writes REFUSED_SHEET into the list at `path` for `refused` (url ->
    names, the first being the one to save the picture as), or removes it
    when nothing was refused. Keeps the Saved ticks of links still refused.
    Returns True when the sheet is there."""
    try:
        wb = load_workbook(path)
    except PermissionError:
        return False
    saved = {}
    if REFUSED_SHEET in wb.sheetnames:
        for row in wb[REFUSED_SHEET].iter_rows(min_row=2, max_col=4, values_only=True):
            if row[2]:
                saved[row[2]] = row[3]
        del wb[REFUSED_SHEET]
    if refused:
        ws = wb.create_sheet(REFUSED_SHEET)
        _header(ws, REFUSED_HEADERS)
        for url, names in refused.items():
            ws.append([names[0], ", ".join(names[1:]), url, saved.get(url) or ""])
            cell = ws.cell(row=ws.max_row, column=3)
            cell.hyperlink = url
            cell.font = Font(color="0563C1", underline="single")
        ticks = DataValidation(type="list", formula1='"Yes"', allow_blank=True)
        ws.add_data_validation(ticks)
        ticks.add(f"D2:D{ws.max_row}")
        _widths(ws, [16, 34, 90, 8])
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    try:
        wb.save(path)
    except PermissionError:
        return False
    if refused:
        log(f"NOTE: the {len(refused)} refused link(s) are in the '{REFUSED_SHEET}' sheet of "
            f"{path.name}, to save the pictures with your browser")
    return bool(refused)


def _host(url):
    try:
        return (urllib.parse.urlsplit(url).hostname or "").lower()
    except ValueError:
        return ""


def _wait_turn(host):
    if not host:
        return
    wait = _last_request.get(host, 0) + PAUSE - time.monotonic()
    if wait > 0:
        time.sleep(wait)
    _last_request[host] = time.monotonic()

INVALID_NAME = re.compile(r'[\\/:*?"<>|]')

# Webshops on Magento serve resized copies from a cache folder, e.g.
#   /media/catalog/product/cache/eb8b5e94e2b138d830e844990d73956e/8/9/x.jpg  (870 px)
#   /media/catalog/product/8/9/x.jpg                                       (1500 px)
# Magento 1 puts a size in between: cache/1/image/600x/<hash>/. Without the
# cache part the URL is the original upload.
MAGENTO_CACHE = re.compile(
    r"/media/catalog/product/cache/(?:\d+/\w+/(?:\d*x\d*/)?)?[0-9a-f]{32}/", re.IGNORECASE)

HEADER_FONT = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
SKIP_FILL = PatternFill("solid", fgColor="FFF2CC")
FAIL_FILL = PatternFill("solid", fgColor="F8CBAD")


class ListInUse(Exception):
    """The list is open in Excel. In a Teams or SharePoint folder Excel locks
    it completely, so it cannot even be read."""


def list_path(folders):
    return folders.supplier / LIST_NAME


def _header(ws, headers):
    ws.append(headers)
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    ws.freeze_panes = "A2"


def _widths(ws, widths):
    for column, width in zip("ABCDEFGHIJ", widths):
        ws.column_dimensions[column].width = width
    # Text, so Excel keeps SAP codes as typed instead of making them numbers.
    # On the column, not on cells: formatted empty cells count as used rows.
    ws.column_dimensions["A"].number_format = "@"


def _add_images_sheet(wb, ws=None):
    ws = ws or wb.create_sheet(IMAGES_SHEET, 0)
    ws.title = IMAGES_SHEET
    _header(ws, HEADERS)
    _widths(ws, IMAGES_WIDTHS)


def _type_dropdown():
    return f'"{",".join(PDF_TYPES)}"'


def _pdf_dropdowns(ws):
    """(Re)places the Type and Language dropdowns."""
    ws.data_validations.dataValidation = []
    last = PDF_FORM_ROWS + 1
    for formula, column in [(_type_dropdown(), "C"), (f'"{",".join(PDF_LANGUAGES)}"', "D")]:
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        dv.add(f"{column}2:{column}{last}")
        ws.add_data_validation(dv)


def _add_pdf_sheet(wb, index=None):
    if index is None and IMAGES_SHEET in wb.sheetnames:
        index = wb.sheetnames.index(IMAGES_SHEET) + 1
    ws = wb.create_sheet(PDF_SHEET, index)
    _header(ws, PDF_HEADERS)
    _widths(ws, [14, 16, 10, 12, 8, 8, 8, 90, 42, 45])
    _pdf_dropdowns(ws)
    # The same name the tool will give the file: month and day get two digits.
    for r in range(2, PDF_FORM_ROWS + 2):
        ws.cell(row=r, column=9, value=(
            f'=IF(H{r}="","",C{r}&"_"&D{r}&"_"&A{r}&"_"&E{r}&"-"'
            f'&TEXT(F{r},"00")&"-"&TEXT(G{r},"00")&".pdf")'))
    return ws


def _headers_of(ws):
    return [_text(c.value) for c in next(ws.iter_rows(min_row=1, max_row=1), ())]


def _has_image_number(ws):
    return "image number" in [h.lower() for h in _headers_of(ws)]


def _upgrade_images_sheet(ws):
    """Puts SAP Code, PG ID and Image number in front of a list from version
    1.5 or older, or adds Image number to one from the first 1.6 build."""
    if _headers_of(ws)[:1] == OLD_HEADERS[:1]:
        ws.insert_cols(1, 3)
        new = HEADERS[:3]
    else:
        ws.insert_cols(3, 1)
        new = [None, None, HEADERS[2]]
    for c, title in enumerate(new, start=1):
        if title:
            cell = ws.cell(row=1, column=c, value=title)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
    for column in "ABCDEF":
        ws.column_dimensions[column].number_format = "General"
    _widths(ws, IMAGES_WIDTHS)


def _upgrade_pdf_sheet(wb, old):
    """A PDF sheet in the layout of the first 1.6 test build: same rows,
    SAP moved to the front next to a new PG ID column."""
    rows = list(old.iter_rows(min_row=2, max_col=7, values_only=True))
    index = wb.sheetnames.index(old.title)
    del wb[old.title]
    new = _add_pdf_sheet(wb, index)
    for r, (doc_type, language, sap, year, month, day, url) in enumerate(rows, start=2):
        for c, value in enumerate([sap, None, doc_type, language, year, month, day, url], start=1):
            if value is not None:
                new.cell(row=r, column=c, value=value)


def _add_howto_sheet(wb):
    how = wb.create_sheet(HOWTO_SHEET)
    how.column_dimensions["A"].width = 110
    for line in [
        "IMAGES sheet: one row per image to place in 2_Image_Downloads. "
        "Click 'Download & rename' in the app.",
        "",
        "SAP Code: the SAP code the image is for. PG ID: the product group of variants, "
        "if any. Paste both columns from STEP.",
        "Image number: 0 (or empty) for the main image, 1, 2, 3 ... for the others. "
        "The tool makes the name: 0 -> 14731396, 1 -> 14731396_d1, 2 -> 14731396_d2.",
        "Source:   a web address (https://...) to download, or the supplier's file name of "
        "a picture you put in 0_Supplier_Downloads or already in 2_Image_Downloads. "
        "It gets its SAP name; the supplier's file goes to 0_Supplier_Downloads\\DONE.",
        "New name: leave it empty: the name comes from SAP Code and Image number, and the "
        "tool fills it in for you. Type it yourself only for a different name, e.g. "
        "14731396_d1 or just _d1. The extension is not used: the tool looks inside the "
        "file and gives it the right one (.jpg, .png, ...).",
        "Result:   filled in by the tool. Leave it empty.",
        "",
        "VARIANTS: fill in the images only for ONE SAP code of a PG ID, one row per image. "
        "Below those rows, leave Source empty on the rows of the other SAP codes of that "
        "PG ID: they get the same images under their own SAP code (fill down, as in "
        "Excel: from the rows just above).",
        "",
        "Example:",
        "  SAP Code   PG ID         Image number   Source",
        "  20570139   PG_23029680   0              https://www.example.com/front.psd",
        "  20570139   PG_23029680   1              https://www.example.com/back.psd",
        "  20570128   PG_23029680                  -> 20570128 and 20570128_d1",
        "  20570117   PG_23029680                  -> 20570117 and 20570117_d1",
        "  7304303                  0              24-185_d0.jpg  -> 7304303",
        "",
        "REFUSED LINKS sheet: only there when a website refused downloads. Open the links "
        "one at a time in your browser, save each picture in 0_Supplier_Downloads under the "
        "name in 'Save as' and click 'Download & rename' again. Nothing else in the list "
        "needs to change.",
        "",
        "PDF sheet: one row per document to place in the PDF folder next to Images "
        "(Assets_downloads\\PDF), in the folder of its type and language, e.g. "
        "PDF\\Safety Data Sheet\\NL. Click 'Download PDFs' in the app.",
        "",
        "SAP Code, PG ID: as on the Images sheet, with the same fill down: a row with an "
        "empty URL gets the documents of the rows of its PG ID just above it. So per "
        "language: one row with the URL, then the other SAP codes of the PG ID below it.",
        "Type:      the document type (dropdown):",
        *(f"             {code:<5} {name}" for code, name in PDF_TYPE_NAMES.items()),
        "Language:  " + ", ".join(PDF_LANGUAGES) + " (dropdown)",
        "Year, Month, Day: the upload date, e.g. 2026  10  21",
        "URL:       the web address of the PDF, or the name of a PDF you put in "
        "0_Supplier_Downloads",
        "DOC name:  shows the name the file will get, e.g. SDS_NLBX_14731396_2026-10-21.pdf. "
        "Do not type in it.",
        "Result:    filled in by the tool. Leave it empty.",
        "",
        "Afterwards, supplier files that were placed for every row move to "
        "0_Supplier_Downloads\\DONE.",
        "",
        "WHEN THE ROUND IS FINISHED: close this list and click 'Archive list' in the app. "
        "A copy with the results goes to 0_Supplier_Downloads\\Lists and the list is empty "
        "again for the next round. Images already converted or zipped are skipped if their "
        "rows stay in the list.",
    ]:
        how.append([line])


def images_sheet(wb):
    for name in (IMAGES_SHEET, OLD_IMAGES_SHEET):
        if name in wb.sheetnames:
            return wb[name]
    return wb.worksheets[0]


def upgrade_list(path):
    """Brings a list made by an older version up to date: 'List' becomes
    'Images' with SAP Code and PG ID in front, the PDF sheet is added or gets
    the current layout and document types, and How to is rewritten. Returns
    True when the list had to change; False when it was current or is open
    in Excel (then it is upgraded next time)."""
    try:
        wb = load_workbook(path)
    except PermissionError:
        return False
    images = images_sheet(wb)
    pdf = wb[PDF_SHEET] if PDF_SHEET in wb.sheetnames else None
    # Old: Source in column A (1.5), or SAP Code and PG ID without Image
    # number (first 1.6 build). Columns someone added or moved are left alone.
    old_images = (_headers_of(images)[:1] == OLD_HEADERS[:1]
                  or (_headers_of(images)[:2] == HEADERS[:2] and not _has_image_number(images)))
    images_current = images.title == IMAGES_SHEET and not old_images
    pdf_current = pdf is not None and _headers_of(pdf)[:2] == PDF_HEADERS[:2]
    types_current = pdf_current and any(
        dv.formula1 == _type_dropdown() for dv in pdf.data_validations.dataValidation)
    if images_current and types_current:
        return False

    images.title = IMAGES_SHEET
    if old_images:
        _upgrade_images_sheet(images)
    if pdf is None:
        _add_pdf_sheet(wb)
    elif not pdf_current:
        _upgrade_pdf_sheet(wb, pdf)
    elif not types_current:
        _pdf_dropdowns(pdf)
    if HOWTO_SHEET in wb.sheetnames:
        del wb[HOWTO_SHEET]
    _add_howto_sheet(wb)
    try:
        wb.save(path)
    except PermissionError:
        return False
    return True


def make_template(folders):
    """Creates an empty list, or upgrades the one there is. Returns its path."""
    path = list_path(folders)
    if path.exists():
        upgrade_list(path)
        return path
    folders.supplier.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    _add_images_sheet(wb, wb.active)
    _add_pdf_sheet(wb)
    _add_howto_sheet(wb)
    wb.save(path)
    return path


def list_rows(folders):
    """(rows on the Images sheet, rows on the PDF sheet) of the list; (0, 0)
    when there is none. Raises ListInUse when it is open in Excel."""
    path = list_path(folders)
    if not path.exists():
        return 0, 0
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise ListInUse(f"{LIST_NAME} is open in Excel.\n\n"
                        "Save it, close it in Excel and try again.") from None
    try:
        images = len(read_rows(images_sheet(wb), HEADERS[:5]))
        pdfs = len(read_rows(wb[PDF_SHEET], PDF_HEADERS[:8])) if PDF_SHEET in wb.sheetnames else 0
        return images, pdfs
    finally:
        wb.close()


def archive_list(folders, log=print):
    """Saves a copy of the list in 0_Supplier_Downloads/Lists, named after
    the date and time, and empties its Images and PDF sheets. Returns the
    copy, or None when the list is missing or empty. Raises ListInUse when
    it is open in Excel; nothing has changed then.

    The sheets are made again from scratch rather than cleared cell by cell:
    the PDF sheet has the DOC name formula and the dropdowns on 500 rows,
    and Result colours, which an emptied sheet would keep."""
    path = list_path(folders)
    if sum(list_rows(folders)) == 0:
        log(f"{LIST_NAME} is already empty - nothing to archive.")
        return None
    folders.lists.mkdir(parents=True, exist_ok=True)
    copy = unique_target(folders.lists, f"{path.stem}_{time.strftime('%Y-%m-%d_%H%M')}.xlsx")
    try:
        wb = load_workbook(path)
        shutil.copy2(path, copy)
    except PermissionError:
        raise ListInUse(f"{LIST_NAME} is open in Excel.\n\n"
                        "Save it, close it in Excel and click 'Archive list' again. "
                        "Nothing has been changed.") from None
    for name in (IMAGES_SHEET, OLD_IMAGES_SHEET, PDF_SHEET, HOWTO_SHEET, REFUSED_SHEET):
        if name in wb.sheetnames:
            del wb[name]
    images = wb.create_sheet(IMAGES_SHEET, 0)
    _add_images_sheet(wb, images)
    _add_pdf_sheet(wb, 1)
    _add_howto_sheet(wb)
    wb.active = 0
    try:
        wb.save(path)
    except PermissionError:
        copy.unlink(missing_ok=True)
        raise ListInUse(f"{LIST_NAME} was opened in Excel in the meantime.\n\n"
                        "Close it and click 'Archive list' again. Nothing has been changed.") from None
    log(f"Archived: {folders.supplier.name}\\{folders.lists.name}\\{copy.name}")
    log(f"{LIST_NAME} is empty again, ready for the next round")
    return copy


def _text(value):
    """Cell value as text. Excel stores 14731396 as a number, maybe 14731396.0."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def read_rows(ws, names):
    """[(row number, value per name...)] for every row with something in one
    of these columns. Columns are found by their header, ignoring case, so
    the order in the sheet does not matter; a missing column reads as empty."""
    rows_iter = ws.iter_rows(values_only=True)
    header = [_text(v).lower() for v in next(rows_iter, ())]
    index = [header.index(n.lower()) if n.lower() in header else None for n in names]
    rows = []
    for number, row in enumerate(rows_iter, start=2):
        values = tuple(row[i] if i is not None and i < len(row) else None for i in index)
        if any(_text(v) for v in values):
            rows.append((number, *values))
    return rows


def read_list(path):
    """[(row number, sap, pg id, image number, source, new name)] as text,
    for every row of the Images sheet that is not empty."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return [(number, *(_text(v) for v in values))
                for number, *values in read_rows(images_sheet(wb), HEADERS[:5])]
    finally:
        wb.close()


def image_stem(sap, new_name, image_number=""):
    """The name an image gets, without extension.

    New name wins when it is filled in: as typed (14731396_d1), or as the
    ending of the SAP code (_d1). Otherwise the SAP code and Image number
    make it: 0 or empty -> 14731396, 1 -> 14731396_d1, 2 -> 14731396_d2.
    An Image number that is not a number gives no name."""
    stem = target_stem(new_name) if new_name else ""
    if stem and not stem.startswith("_"):
        return stem
    if not sap:
        return stem
    if stem:
        return sap + stem
    if not image_number or image_number == "0":
        return sap
    return f"{sap}_d{image_number}" if image_number.isdigit() else ""


def variant_ending(sap, stem):
    """What comes after the SAP code: '' for 17206778, '_d1' for
    17206778_d1. None when the name does not start with a SAP code, so it
    cannot be given to the other variants."""
    if sap and stem.lower().startswith(sap.lower()):
        return stem[len(sap):]
    match = re.match(r"^\d+(.*)$", stem)
    return match.group(1) if match else None


def fill_down(rows, has_source, ending_of):
    """The rows of one SAP code of a PG ID are copied to the other SAP codes
    of that PG ID whose rows have no source: STEP keeps variants under one PG
    ID, and they share their images and documents.

    It works as a fill down in Excel: a variant gets the rows with a source
    directly above it in its PG ID (the block it hangs under). So a list with
    a block of NL documents and its variants, then a block of FR documents
    and the same variants again, gives each variant one NL and one FR
    document, not three of each. A variant above every source row of its PG
    ID gets all of them.

    `rows` are (row number, sap, pg id, ...); `has_source(row)` says whether
    a row brings a file; `ending_of(row)` gives what makes it distinct (the
    _d1 of an image, the type and language of a document), or None. Returns
    {row number of a variant: [source rows]}, one per ending, first row wins."""
    def add(group, row):
        ending = ending_of(row)
        if ending is not None and all(ending_of(r) != ending for r in group):
            group.append(row)

    everything = {}              # pg id -> every source row, for variants above them
    for row in rows:
        if row[2] and has_source(row):
            add(everything.setdefault(row[2].lower(), []), row)

    block = {}                   # pg id -> the source rows just above
    in_block = {}                # pg id -> was its last row a source row?
    variants = {}
    for row in rows:
        number, sap, pg = row[:3]
        if not pg:
            continue
        key = pg.lower()
        if has_source(row):
            if not in_block.get(key):
                block[key] = []
            add(block[key], row)
            in_block[key] = True
        else:
            in_block[key] = False
            sources = block.get(key) or everything.get(key)
            if sap and sources:
                variants[number] = list(sources)
    return variants


def combine_results(entries):
    """One Result cell for a row that placed several files (a variant that
    got all images of its PG ID): failed when one failed. Files with the
    same outcome share one line: 'OK (from ...): 20570128, 20570128_d1'."""
    kinds = [kind for kind, _, _ in entries]
    kind = "failed" if "failed" in kinds else "ok" if "ok" in kinds else "skipped"
    if len(entries) == 1:
        return kind, entries[0][1]
    by_text = {}
    for _, text, name in entries:
        by_text.setdefault(text, []).append(name)
    return kind, "; ".join(f"{text}: {', '.join(names)}" for text, names in by_text.items())


def is_url(source):
    return source.lower().startswith(("http://", "https://"))


def target_stem(new_name):
    """'14731396_d1.jpg' -> '14731396_d1'. Only an image extension is cut off,
    so a name that merely contains a dot keeps it."""
    path = Path(new_name)
    return path.stem if path.suffix.lower() in IMAGE_EXTS | {".jpeg"} else new_name


def real_extension(path):
    """(extension, format) from the file's contents, or (None, reason)."""
    try:
        with Image.open(path) as img:
            fmt = img.format
    except Exception:
        return None, "not an image"
    ext = FORMAT_EXTS.get(fmt)
    if ext is None:
        return None, f"{fmt} images are not supported"
    return ext, fmt


def download_with_windows(url, part):
    """Downloads with URLDownloadToFile, the function the old Supplier
    downloader macro used. Bot protection such as Imperva (ansell.com) refuses
    Python with a 403 but lets Windows' own download stack through. Returns
    True when a file came."""
    if sys.platform != "win32":
        return False
    import ctypes
    # The download runs in the app's worker thread, where COM is not set up yet.
    ctypes.windll.ole32.CoInitializeEx(None, 2)  # COINIT_APARTMENTTHREADED
    result = ctypes.windll.urlmon.URLDownloadToFileW(None, url, str(part), 0, None)
    return result == 0 and part.exists() and part.stat().st_size > 0


def download(url, target, language=None):
    """Downloads to `target` via a .part file, so a broken download never
    leaves a half file under the real name. Returns None or an error text.
    Waits PAUSE seconds between requests to one website and asks nothing more
    of a website that blocks (see REFUSALS_TO_STOP). `language` (a PDF row's
    NLBX, FRBX, ENBX) asks the website for that language (accept_language)."""
    host = _host(url)
    if host in _blocked:
        return BLOCKED
    part = target.with_name(target.name + ".part")
    headers = {"User-Agent": USER_AGENT}
    if accept_language(language):
        headers["Accept-Language"] = accept_language(language)
    request = urllib.request.Request(url, headers=headers)
    _wait_turn(host)
    try:
        with urllib.request.urlopen(request, timeout=TIMEOUT) as response, open(part, "wb") as out:
            shutil.copyfileobj(response, out)
        _refusals.pop(host, None)
        if part.stat().st_size == 0:
            part.unlink()
            return "empty file"
        part.replace(target)
        return None
    except urllib.error.HTTPError as e:
        error = f"HTTP {e.code}"
        part.unlink(missing_ok=True)
        try:
            _wait_turn(host)
            if download_with_windows(url, part):
                _refusals.pop(host, None)
                part.replace(target)
                return None
        except Exception:
            pass  # report the original HTTP error, that one says more
        if e.code in (403, 429):
            _refusals[host] = _refusals.get(host, 0) + 1
            # 429 is "too many requests": the website says it outright.
            if e.code == 429 or _refusals[host] >= REFUSALS_TO_STOP:
                _blocked.add(host)
    except urllib.error.URLError as e:
        if isinstance(e.reason, socket.gaierror):
            error = "website not found"
        elif isinstance(e.reason, (socket.timeout, TimeoutError)):
            error = f"no answer within {TIMEOUT} s"
        else:
            error = str(e.reason)
    except (socket.timeout, TimeoutError):
        error = f"no answer within {TIMEOUT} s"
    except Exception as e:
        error = str(e) or type(e).__name__
    part.unlink(missing_ok=True)
    return error


def original_url(url):
    """The full-size original behind a Magento cache URL, or None."""
    original = MAGENTO_CACHE.sub("/media/catalog/product/", url, count=1)
    return original if original != url else None


def fetch(url, target):
    """Downloads `url`, but tries the original first when it is a resized
    cache copy. Returns (error, used_original)."""
    original = original_url(url)
    if original:
        if download(original, target) is None and real_extension(target)[0]:
            return None, True
        target.unlink(missing_ok=True)
    return download(url, target), False


def find_local(folders, source, also_downloads=False):
    """The file in 0_Supplier_Downloads/ that `source` names, ignoring case.
    A name without extension matches when exactly one file has that stem.

    With `also_downloads`, 2_Image_Downloads/ is searched next: colleagues
    put supplier pictures they already have straight there, and in 1.9.6
    those rows got "Not found" while Convert sent the pictures to STEP under
    the supplier's name (h-Green 12924.jpg). An image whose name differs only
    in its extension also matches (h-Green 12924.png listed, .jpg saved),
    when it is the only one with that stem: the extension in the list is
    never used anyway."""
    def search(directory):
        files = [p for p in directory.iterdir() if p.is_file()]
        wanted = source.lower()
        for p in files:
            if p.name.lower() == wanted:
                return p
        stem = Path(source).stem.lower() if Path(source).suffix.lower() in IMAGE_EXTS else wanted
        same_stem = [p for p in files if p.stem.lower() == stem
                     and (p.suffix.lower() in IMAGE_EXTS or not Path(source).suffix)]
        return same_stem[0] if len(same_stem) == 1 else None

    found = search(folders.supplier)
    if found is None and also_downloads and folders.downloads.is_dir():
        found = search(folders.downloads)
    return found


def existing_with_stem(directory, stem):
    """An image in `directory` with this stem and any image extension."""
    wanted = stem.lower()
    for p in directory.iterdir():
        if p.is_file() and p.stem.lower() == wanted and p.suffix.lower() in IMAGE_EXTS:
            return p
    return None


def write_results(path, rows, results, log, sheet=images_sheet, column=5, headers=HEADERS,
                  names=None):
    """Fills the Result column of `sheet`, and with `names` ({row number:
    name}) the empty New name cells, so the list shows what each row was
    called. A New name typed in is never replaced. When the list was opened
    in Excel in the meantime it can be neither read nor saved, so a copy next
    to it gets the rows (row number, values...) and their results instead.
    Returns the path that holds the results."""
    def fill(ws):
        nonlocal column
        headers_now = [h.lower() for h in _headers_of(ws)]
        if "result" in headers_now:
            column = headers_now.index("result") + 1
        if ws.cell(row=1, column=column).value in (None, ""):
            ws.cell(row=1, column=column, value="Result").font = HEADER_FONT
        for number, (kind, text) in results.items():
            cell = ws.cell(row=number, column=column, value=text)
            cell.fill = {"ok": OK_FILL, "skipped": SKIP_FILL}.get(kind, FAIL_FILL)
        if names and "new name" in headers_now:
            name_column = headers_now.index("new name") + 1
            for number, name in names.items():
                cell = ws.cell(row=number, column=name_column)
                if _text(cell.value) == "":
                    cell.value = name

    try:
        wb = load_workbook(path)
        fill(sheet(wb))
        wb.save(path)
        return path
    except PermissionError:
        pass

    wb = Workbook()
    ws = wb.active
    _header(ws, headers)
    for number, *values in rows:
        for c, value in enumerate(values, start=1):
            ws.cell(row=number, column=c, value=value)
    fill(ws)
    for c in range(1, len(headers) + 1):
        ws.column_dimensions[chr(64 + c)].width = 90 if headers[c - 1] in ("Source", "URL") else 22
    copy = path.with_name(f"{path.stem}_result_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
    wb.save(copy)
    log(f"NOTE: {path.name} is open in Excel, so the results are in {copy.name}")
    return copy


def prepare(folders, log=print):
    """Processes the list. Returns a stats dict, or None when the list is
    missing or empty."""
    path = list_path(folders)
    if not path.exists():
        make_template(folders)
        log(f"No list yet: {LIST_NAME} has been created in {folders.supplier.name}. "
            "Fill it in and try again.")
        return None

    upgrade_list(path)
    try:
        rows = read_list(path)
    except PermissionError:
        log(f"ERROR: {LIST_NAME} is open in Excel and cannot be read")
        raise ListInUse(f"{LIST_NAME} is open in Excel.\n\n"
                        "Save it, close it in Excel and click 'Download & rename' again. "
                        "Nothing has been changed.") from None
    if not rows:
        log(f"{LIST_NAME} is empty - nothing to do.")
        return None

    folders.downloads.mkdir(parents=True, exist_ok=True)
    log(f"{len(rows)} row(s) in {LIST_NAME}")

    # Every image to place: (row number, source, stem, name as listed, PG ID,
    # stem of the picture it copies). A variant row without source gets one
    # job per image of its PG ID; its PG ID field says where they come from
    # ("20570139, PG_23029680"), for the Result column. Variants are not
    # copied here but after conversion (see image_convert): only their
    # pictures land in 2_Image_Downloads, once.
    donors = fill_down(rows, has_source=lambda r: bool(r[4]),
                       ending_of=lambda r: variant_ending(r[1], image_stem(r[1], r[5], r[3])))
    jobs = []
    filled = 0
    for number, sap, pg, image_number, source, new_name in rows:
        if not source and number in donors:
            for _, donor_sap, _, donor_number, donor_source, donor_name in donors[number]:
                donor_stem = image_stem(donor_sap, donor_name, donor_number)
                ending = variant_ending(donor_sap, donor_stem)
                jobs.append((number, donor_source, sap + ending, "", f"{donor_sap}, {pg}",
                             donor_stem))
            filled += 1
        else:
            jobs.append((number, source, image_stem(sap, new_name, image_number), new_name, pg,
                         None))
    variants = {}                # variant stem -> stem of its picture, for after conversion
    if filled:
        log(f"{filled} variant row(s) get the images of their PG ID")

    stats = {"ok": 0, "skipped": 0, "failed": [], "moved": 0, "result_file": None,
             "variants": 0, "refused": 0}   # ok includes the variants
    refused = {}                 # url the website refused -> names, the first to save it as
    results = {}                 # row number -> [(kind, text, file name)]
    downloaded = {}              # url -> (temp file, error, used original)
    placed = {}                  # lower-case stem -> source that placed it this round
    rows_per_local = {}          # local file -> list of kinds of its rows
    # In the local temp folder, not next to the list: the person folder is
    # usually synced to Teams, where half downloads would be uploaded too and
    # the folder comes back read-only, so it could not be removed afterwards.
    temp_dir = Path(tempfile.mkdtemp(prefix="ImageConverterSTEP_"))
    start_round()
    # Names converted (1_Converted_images) or zipped (5_Uploaded) in an earlier
    # run, read once: 5_Uploaded holds thousands of files after a few months.
    done_before = {}
    for directory in (folders.converted, folders.uploaded):
        if directory.is_dir():
            for p in directory.iterdir():
                if p.is_file() and p.suffix.lower() in IMAGE_EXTS:
                    done_before.setdefault(p.stem.lower(), p)

    def record(number, name, kind, text, local=None):
        results.setdefault(number, []).append((kind, text, name))
        if kind == "ok":
            stats["ok"] += 1
        elif kind == "skipped":
            stats["skipped"] += 1
        else:
            stats["failed"].append((number, text))
        if local is not None:
            rows_per_local.setdefault(local, []).append(kind)

    def waiting_in_downloads(source):
        """The file in 2_Image_Downloads that a file name in Source points
        to, or None. A row skipped because its SAP name is there already
        still has to take that file out of the folder (see the moves below)."""
        if not source or is_url(source):
            return None
        found = find_local(folders, source, also_downloads=True)
        return found if found is not None and found.parent == folders.downloads else None

    # A link on several rows (two SAP codes with the same picture, without a
    # PG ID) needs only one picture saved by hand, under any of its names:
    # REFUSED_SHEET asks for only the first. Looked up before the loop, so it
    # does not matter which of the names comes first in the list.
    by_hand_for = {}             # url -> file saved by hand for it
    for _, source, stem, _, _, donor_stem in jobs:
        if source and is_url(source) and source not in by_hand_for and (donor_stem or stem):
            found = find_local(folders, donor_stem or stem)
            if found is not None:
                by_hand_for[source] = found

    try:
        for number, source, stem, new_name, pg, donor_stem in jobs:
            label = f"row {number}"
            if not source:
                why = (f"no Source, and no row of {pg} has one" if pg else "no source")
                record(number, stem, "failed", f"Failed: {why}")
                log(f"ERROR {label}: {why}" + (f" for {stem}" if stem else ""))
                continue
            if not stem:
                why = "no name: fill in SAP Code (and Image number as a number) or New name"
                record(number, stem, "failed", f"Failed: {why}")
                log(f"ERROR {label}: {why}, for {source}")
                continue
            if "," in stem:
                # The names the tool wrote on a variant row (444.jpg, 444_d1.jpg),
                # still there after a Source was added to that row.
                record(number, stem, "failed", "Failed: New name holds several names; empty it")
                log(f"ERROR {label}: New name '{new_name}' holds several names")
                continue
            if INVALID_NAME.search(stem):
                record(number, stem, "failed", "Failed: name contains \\ / : * ? \" < > |")
                log(f"ERROR {label}: '{new_name}' is not a valid file name")
                continue

            # Same SAP name twice in this round: from the same source it is a
            # repeated row, from another source a conflict.
            if stem.lower() in placed:
                if placed[stem.lower()] == source:
                    record(number, stem, "skipped", "Skipped: repeated row")
                    log(f"DUPLICATE {label}: {source} -> {stem} is already on an earlier row")
                else:
                    record(number, stem, "failed", f"Failed: {stem} already comes from {placed[stem.lower()]}")
                    log(f"ERROR {label}: {stem} is also given to {placed[stem.lower()]}")
                continue
            existing = existing_with_stem(folders.downloads, stem)
            if existing is not None:
                # Source is that very file: the picture already has its SAP
                # name in 2_Image_Downloads, which is what the row asks for.
                if (not is_url(source) and not donor_stem
                        and find_local(folders, source, also_downloads=True) == existing):
                    placed[stem.lower()] = source
                    record(number, stem, "ok", f"OK ({existing.name} already has its SAP name)")
                    log(f"OK {label}: {existing.name} already has its SAP name")
                    continue
                record(number, stem, "skipped", f"Skipped: {existing.name} already exists",
                       waiting_in_downloads(source))
                log(f"NOTE {label}: {existing.name} is already in {folders.downloads.name}, not overwritten")
                continue
            earlier = done_before.get(stem.lower())
            if earlier is not None:
                where = earlier.parent.name
                record(number, stem, "skipped", f"Skipped: already in {where}",
                       waiting_in_downloads(source))
                log(f"NOTE {label}: {earlier.name} is already in {where}, not downloaded again "
                    "(to replace it, delete it there first)")
                continue

            local = None
            from_original = False
            # A picture the user saved by hand under its name (see
            # REFUSED_SHEET) takes the place of a link the website refused. A
            # variant looks for its donor's name, the name on the page.
            by_hand = by_hand_for.get(source) if is_url(source) else None
            if by_hand is not None:
                local = origin = by_hand
            elif is_url(source):
                if source not in downloaded:
                    temp = temp_dir / f"download_{len(downloaded) + 1}"
                    error, from_original = fetch(source, temp)
                    downloaded[source] = (None if error else temp, error, from_original)
                temp, error, from_original = downloaded[source]
                if error:
                    record(number, stem, "failed", f"Download failed: {error}")
                    log(f"ERROR {label}: download failed ({error}): {source}")
                    if is_refusal(error):
                        names = refused.setdefault(source, [])
                        for n in (donor_stem, stem):
                            if n and n not in names:
                                names.append(n)
                    continue
                origin = temp
            else:
                local = find_local(folders, source, also_downloads=True)
                if local is None:
                    record(number, stem, "failed",
                           f"Not found in {folders.supplier.name} or {folders.downloads.name}")
                    log(f"ERROR {label}: {source} not found in {folders.supplier.name} "
                        f"or {folders.downloads.name}")
                    continue
                origin = local
            if local is not None and too_long(local):
                record(number, stem, "failed", f"Failed: {NAME_TOO_LONG}", local)
                log_too_long(log, label, local, "give it a shorter name and put that in Source")
                continue

            ext, fmt = real_extension(origin)
            if ext is None:
                record(number, stem, "failed", f"Failed: {fmt}", local)
                log(f"ERROR {label}: {source} - {fmt}, not placed")
                continue

            if donor_stem:
                # A variant: its picture is checked, and copied as .jpg after
                # conversion. Not logged one by one: a PG ID of 30 variants with
                # 4 pictures would be 120 lines.
                variants[stem] = donor_stem
                placed[stem.lower()] = source
                record(number, stem, "ok", f"OK (from {pg}; copied after conversion)", local)
                stats["variants"] += 1
                continue

            target = folders.downloads / (stem + ext)
            if too_long(target):
                record(number, stem, "failed", f"Failed: {FOLDER_TOO_LONG}", local)
                log_too_long(log, label, target, "choose a person folder with a shorter path")
                continue
            try:
                shutil.copy2(origin, target)
            except Exception as e:
                record(number, stem, "failed", f"Failed: {e}", local)
                log(f"ERROR {label}: cannot write {target.name}: {e}")
                continue
            placed[stem.lower()] = source

            listed_ext = Path(new_name).suffix.lower()
            notes = []
            if listed_ext and listed_ext != ext and not (listed_ext == ".jpeg" and ext == ".jpg"):
                notes.append(f"is {fmt}, so {target.name}")
            if from_original:
                notes.append("original instead of cache")
            if by_hand is not None:
                notes.append(f"from {by_hand.name}, saved by hand")
            text = f"OK ({'; '.join(notes)})" if notes else "OK"
            record(number, stem, "ok", text, local)
            short = source if len(source) <= 60 else "…" + source[-59:]
            log(f"OK: {short} -> {target.name}" + (f"  ({'; '.join(notes)})" if notes else ""))
            if not ag.NAME_PATTERN.match(stem):
                log(f"WARNING {label}: {stem} does not look like a SAP name (123456 or 123456_d1)")
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    # A supplier file is done when every row that uses it placed an image or
    # was a repeat. One failed row keeps it here, to fix and run again.
    # One that came from 2_Image_Downloads never stays there, or Convert
    # would send it to STEP under the supplier's name after all: with a failed
    # row it goes to 0_Supplier_Downloads, where the next run finds it.
    for local, kinds in rows_per_local.items():
        if not local.exists():
            continue
        from_downloads = local.parent == folders.downloads
        if all(k == "ok" or (from_downloads and k == "skipped") for k in kinds):
            try:
                folders.supplier_done.mkdir(parents=True, exist_ok=True)
                shutil.move(str(local), str(unique_target(folders.supplier_done, local.name)))
                stats["moved"] += 1
            except Exception as e:
                log(f"ERROR moving {local.name} to DONE: {e}")
        elif from_downloads:
            try:
                shutil.move(str(local), str(unique_target(folders.supplier, local.name)))
                log(f"NOTE: {local.name} moved from {folders.downloads.name} to "
                    f"{folders.supplier.name}: not every row with it worked")
            except Exception as e:
                log(f"ERROR moving {local.name} out of {folders.downloads.name}: {e}")

    log_blocked(log)
    stats["refused"] = len(refused)
    (folders.supplier / OLD_REFUSED_PAGE).unlink(missing_ok=True)
    add_variants(folders, variants)
    # The name of every row for an empty New name cell; a variant row lists
    # all of its names. Always .jpg, the name it ends up with after the
    # conversion, even for a PNG: the extension in the list is not used
    # (target_stem), so the next run with the same list reads the same names.
    names = {n: ", ".join(dict.fromkeys(name + ".jpg" for _, _, name in e if name))
             for n, e in results.items()}
    stats["result_file"] = write_results(
        path, rows, {n: combine_results(e) for n, e in results.items()}, log,
        names={n: name for n, name in names.items() if name})
    # In the copy when the list is open in Excel: that is where the user looks.
    write_refused_sheet(stats["result_file"], refused, log)

    log("")
    log(f"Done: {stats['ok'] - stats['variants']} placed in {folders.downloads.name}, "
        f"{stats['skipped']} skipped, {len(stats['failed'])} failed")
    if stats["variants"]:
        log(f"  {stats['variants']} variant image(s) get their picture as .jpg "
            "when you convert (step 3)")
    if stats["moved"]:
        log(f"  {stats['moved']} supplier file(s) moved to "
            f"{folders.supplier.name}\\{folders.supplier_done.name}")
    return stats
