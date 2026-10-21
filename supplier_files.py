"""
Turns supplier images into files with SAP names in 2_Image_Downloads/, from
one Excel list: 0_Supplier_Downloads/Rename_list.xlsx.

Replaces two Excel macros: RENAME.xlsm (old name -> new name, with the path
pasted in by hand) and Supplier downloader.xlsm (URL -> name). Each row of
the list has

  Source    a URL, or the name of a file in 0_Supplier_Downloads/
  New name  the SAP name, e.g. 14731396 or 14731396_d1.jpg
  Result    filled in by the tool

One source may appear on several rows: a supplier often uses one picture for
several SAP codes. Local files are therefore copied, not moved, and a URL
that appears more than once is downloaded only once.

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
there, with any image extension, is skipped. Supplier files whose rows all
succeeded move to 0_Supplier_Downloads/DONE/ afterwards.
"""

import re
import shutil
import socket
import sys
import tempfile
import time
import urllib.error
import urllib.request
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

import asset_guidelines as ag
# Importing image_convert also registers the AVIF and HEIC readers with Pillow.
from image_convert import IMAGE_EXTS, unique_target
from PIL import Image

LIST_NAME = "Rename_list.xlsx"
HEADERS = ["Source", "New name", "Result"]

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
}

# Many webshops refuse Python's default user agent with a 403.
USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
TIMEOUT = 30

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


def make_template(folders):
    """Creates an empty list, unless there already is one. Returns its path."""
    path = list_path(folders)
    if path.exists():
        return path
    folders.supplier.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "List"
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    ws.column_dimensions["A"].width = 90
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 45
    ws.freeze_panes = "A2"
    # Text, so Excel keeps SAP codes as typed instead of making them numbers.
    # On the column, not on cells: formatted empty cells count as used rows.
    ws.column_dimensions["B"].number_format = "@"

    how = wb.create_sheet("How to")
    how.column_dimensions["A"].width = 110
    for line in [
        "One row per image to place in 2_Image_Downloads. Only the 'List' sheet is read.",
        "",
        "Source:   a web address (https://...) to download, or the name of a file "
        "you put in 0_Supplier_Downloads.",
        "New name: the SAP name, e.g. 14731396 or 14731396_d1. The extension is not used: "
        "the tool looks inside the file and gives it the right one (.jpg, .png, .webp, ...).",
        "Result:   filled in by the tool. Leave it empty.",
        "",
        "The same source may be on several rows, for several SAP codes.",
        "",
        "Examples:",
        "  https://www.example.com/images/8900-0807-01_full.jpg     13169385_d1.jpg",
        "  24-185_d0.jpg                                            14731396.jpg",
        "  24-185_d0.jpg                                            14731385.jpg",
        "",
        "Afterwards, supplier files that were placed for every row move to "
        "0_Supplier_Downloads\\DONE. Empty the list before the next round.",
    ]:
        how.append([line])
    wb.save(path)
    return path


def _text(value):
    """Cell value as text. Excel stores 14731396 as a number, maybe 14731396.0."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def read_list(path):
    """[(row number, source, new name)] for every row that is not empty."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb["List"] if "List" in wb.sheetnames else wb.worksheets[0]
        rows = []
        for number, row in enumerate(ws.iter_rows(min_row=2, max_col=2, values_only=True), start=2):
            source, new_name = (_text(v) for v in (tuple(row) + (None, None))[:2])
            if source or new_name:
                rows.append((number, source, new_name))
        return rows
    finally:
        wb.close()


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


def download(url, target):
    """Downloads to `target` via a .part file, so a broken download never
    leaves a half file under the real name. Returns None or an error text."""
    part = target.with_name(target.name + ".part")
    request = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(request, timeout=TIMEOUT) as response, open(part, "wb") as out:
            shutil.copyfileobj(response, out)
        if part.stat().st_size == 0:
            part.unlink()
            return "empty file"
        part.replace(target)
        return None
    except urllib.error.HTTPError as e:
        error = f"HTTP {e.code}"
        part.unlink(missing_ok=True)
        try:
            if download_with_windows(url, part):
                part.replace(target)
                return None
        except Exception:
            pass  # report the original HTTP error, that one says more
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


def find_local(folders, source):
    """The file in 0_Supplier_Downloads/ that `source` names, ignoring case.
    A name without extension matches when exactly one file has that stem."""
    files = [p for p in folders.supplier.iterdir() if p.is_file()]
    wanted = source.lower()
    for p in files:
        if p.name.lower() == wanted:
            return p
    if not Path(source).suffix:
        same_stem = [p for p in files if p.stem.lower() == wanted]
        if len(same_stem) == 1:
            return same_stem[0]
    return None


def existing_with_stem(directory, stem):
    """An image in `directory` with this stem and any image extension."""
    wanted = stem.lower()
    for p in directory.iterdir():
        if p.is_file() and p.stem.lower() == wanted and p.suffix.lower() in IMAGE_EXTS:
            return p
    return None


def write_results(path, rows, results, log):
    """Fills the Result column. When the list was opened in Excel in the
    meantime it can be neither read nor saved, so a copy next to it gets the
    rows and their results instead. Returns the path that holds the results."""
    def fill(ws):
        if ws.cell(row=1, column=3).value in (None, ""):
            ws.cell(row=1, column=3, value="Result").font = HEADER_FONT
        for number, (kind, text) in results.items():
            cell = ws.cell(row=number, column=3, value=text)
            cell.fill = {"ok": OK_FILL, "skipped": SKIP_FILL}.get(kind, FAIL_FILL)

    try:
        wb = load_workbook(path)
        fill(wb["List"] if "List" in wb.sheetnames else wb.worksheets[0])
        wb.save(path)
        return path
    except PermissionError:
        pass

    wb = Workbook()
    ws = wb.active
    ws.title = "List"
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    for number, source, new_name in rows:
        ws.cell(row=number, column=1, value=source)
        ws.cell(row=number, column=2, value=new_name)
    fill(ws)
    ws.column_dimensions["A"].width = 90
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 45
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

    stats = {"ok": 0, "skipped": 0, "failed": [], "moved": 0, "result_file": None}
    results = {}                 # row number -> (kind, text)
    downloaded = {}              # url -> (temp file, error, used original)
    placed = {}                  # lower-case stem -> source that placed it this round
    rows_per_local = {}          # local file -> list of kinds of its rows
    # In the local temp folder, not next to the list: the person folder is
    # usually synced to Teams, where half downloads would be uploaded too and
    # the folder comes back read-only, so it could not be removed afterwards.
    temp_dir = Path(tempfile.mkdtemp(prefix="ImageConverterSTEP_"))

    def record(number, kind, text, local=None):
        results[number] = (kind, text)
        if kind == "ok":
            stats["ok"] += 1
        elif kind == "skipped":
            stats["skipped"] += 1
        else:
            stats["failed"].append((number, text))
        if local is not None:
            rows_per_local.setdefault(local, []).append(kind)

    try:
        for number, source, new_name in rows:
            label = f"row {number}"
            if not source:
                record(number, "failed", "Failed: no source")
                log(f"ERROR {label}: no source for {new_name}")
                continue
            if not new_name:
                record(number, "failed", "Failed: no new name")
                log(f"ERROR {label}: no new name for {source}")
                continue
            stem = target_stem(new_name)
            if INVALID_NAME.search(stem):
                record(number, "failed", "Failed: name contains \\ / : * ? \" < > |")
                log(f"ERROR {label}: '{new_name}' is not a valid file name")
                continue

            # Same SAP name twice in this round: from the same source it is a
            # repeated row, from another source a conflict.
            if stem.lower() in placed:
                if placed[stem.lower()] == source:
                    record(number, "skipped", "Skipped: repeated row")
                    log(f"DUPLICATE {label}: {source} -> {stem} is already on an earlier row")
                else:
                    record(number, "failed", f"Failed: {stem} already comes from {placed[stem.lower()]}")
                    log(f"ERROR {label}: {stem} is also given to {placed[stem.lower()]}")
                continue
            existing = existing_with_stem(folders.downloads, stem)
            if existing is not None:
                record(number, "skipped", f"Skipped: {existing.name} already exists")
                log(f"NOTE {label}: {existing.name} is already in {folders.downloads.name}, not overwritten")
                continue

            local = None
            from_original = False
            if is_url(source):
                if source not in downloaded:
                    temp = temp_dir / f"download_{len(downloaded) + 1}"
                    error, from_original = fetch(source, temp)
                    downloaded[source] = (None if error else temp, error, from_original)
                temp, error, from_original = downloaded[source]
                if error:
                    record(number, "failed", f"Download failed: {error}")
                    log(f"ERROR {label}: download failed ({error}): {source}")
                    continue
                origin = temp
            else:
                local = find_local(folders, source)
                if local is None:
                    record(number, "failed", f"Not found in {folders.supplier.name}")
                    log(f"ERROR {label}: {source} not found in {folders.supplier.name}")
                    continue
                origin = local

            ext, fmt = real_extension(origin)
            if ext is None:
                record(number, "failed", f"Failed: {fmt}", local)
                log(f"ERROR {label}: {source} - {fmt}, not placed")
                continue

            target = folders.downloads / (stem + ext)
            try:
                shutil.copy2(origin, target)
            except Exception as e:
                record(number, "failed", f"Failed: {e}", local)
                log(f"ERROR {label}: cannot write {target.name}: {e}")
                continue
            placed[stem.lower()] = source

            listed_ext = Path(new_name).suffix.lower()
            notes = []
            if listed_ext and listed_ext != ext and not (listed_ext == ".jpeg" and ext == ".jpg"):
                notes.append(f"is {fmt}, so {target.name}")
            if from_original:
                notes.append("original instead of cache")
            text = f"OK ({'; '.join(notes)})" if notes else "OK"
            record(number, "ok", text, local)
            short = source if len(source) <= 60 else "…" + source[-59:]
            log(f"OK: {short} -> {target.name}" + (f"  ({'; '.join(notes)})" if notes else ""))
            if not ag.NAME_PATTERN.match(stem):
                log(f"WARNING {label}: {stem} does not look like a SAP name (123456 or 123456_d1)")
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    # A supplier file is done when every row that uses it placed an image or
    # was a repeat. One failed row keeps it here, to fix and run again.
    for local, kinds in rows_per_local.items():
        if all(k == "ok" for k in kinds) and local.exists():
            try:
                folders.supplier_done.mkdir(parents=True, exist_ok=True)
                shutil.move(str(local), str(unique_target(folders.supplier_done, local.name)))
                stats["moved"] += 1
            except Exception as e:
                log(f"ERROR moving {local.name} to DONE: {e}")

    stats["result_file"] = write_results(path, rows, results, log)

    log("")
    log(f"Done: {stats['ok']} placed in {folders.downloads.name}, "
        f"{stats['skipped']} skipped, {len(stats['failed'])} failed")
    if stats["moved"]:
        log(f"  {stats['moved']} supplier file(s) moved to "
            f"{folders.supplier.name}\\{folders.supplier_done.name}")
    return stats
