"""
Downloads supplier documents (safety data sheets, technical sheets, ...) and
gives them their STEP name, from the PDF sheet of Rename_list.xlsx.

Replaces the 'Create DOC name' sheet of Supplier downloader.xlsm. Each row has

  SAP Code  the SAP code the document is for
  PG ID     the product group of variants, if any: a row with SAP Code and
            PG ID but no URL gets every document of that PG ID (fill down)
  Type      the STEP code: DOC, EPD, FC, FNIS, GWP, GTC, IFU, PEF, SVHC, SDS,
            SC or TS (see supplier_files.PDF_TYPE_NAMES)
  Language  ENBX, FRBX or NLBX
  Year, Month, Day   the upload date
  URL       a URL, or the name of a PDF in 0_Supplier_Downloads/
  DOC name  a formula that shows the name while filling in; not read
  Result    filled in by the tool

and the file gets TYPE_LANGUAGE_SAP_YYYY-MM-DD.pdf, e.g.
SDS_NLBX_14731396_2026-10-21.pdf. Unlike the macro, month and day always
get two digits, whatever was typed. The name is built here from the
columns, not taken from the formula: a list saved by the tool itself has no
calculated values in it until Excel opens it.

The files land in the PDF folder next to the Images folder, in the folder of
their type and language: PDF/Safety Data Sheet/NL/SDS_NLBX_....pdf. Every
person's PDF folder has that structure already. A download that
is not a PDF (an HTML error page, an image) is not placed, and nothing there
is overwritten. As with images, a URL on several rows is downloaded once and
supplier files whose rows all succeeded move to 0_Supplier_Downloads/DONE/.
"""

import datetime
import re
import shutil
import tempfile
from pathlib import Path

from openpyxl import load_workbook

import supplier_files as sf
from image_convert import unique_target

SAP_PATTERN = re.compile(r"^\d+$")


def _number(value):
    """A whole number from a cell: 10, 10.0 or "10"; None otherwise."""
    text = sf._text(value)
    return int(text) if text.isdigit() else None


def read_pdf_list(path):
    """[(row number, sap, pg id, type, language, year, month, day, url)] for
    every row that is not empty, or None when the list has no PDF sheet.
    SAP, PG ID and URL are text; the others as Excel has them."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sf.PDF_SHEET not in wb.sheetnames:
            return None
        return [(number, sf._text(sap), sf._text(pg), doc_type, language, year, month, day,
                 sf._text(url))
                for number, sap, pg, doc_type, language, year, month, day, url
                in sf.read_rows(wb[sf.PDF_SHEET], sf.PDF_HEADERS[:8])]
    finally:
        wb.close()


def doc_name(doc_type, language, sap, year, month, day):
    """(file name, None) or (None, why not)."""
    doc_type, language, sap = (sf._text(v).upper() for v in (doc_type, language, sap))
    if doc_type not in sf.PDF_TYPES:
        return None, f"Type must be one of {', '.join(sf.PDF_TYPES)}" if doc_type else "no Type"
    if language not in sf.PDF_LANGUAGES:
        return None, (f"Language must be one of {', '.join(sf.PDF_LANGUAGES)}"
                      if language else "no Language")
    if not SAP_PATTERN.match(sap):
        return None, "SAP must be a number" if sap else "no SAP"
    y, m, d = (_number(v) for v in (year, month, day))
    if None in (y, m, d):
        return None, "Year, Month and Day must all be filled in as numbers"
    try:
        date = datetime.date(y, m, d)
    except ValueError:
        return None, f"{y}-{m}-{d} is not a date"
    if y < 1000:
        return None, f"Year {y} must have four digits"
    return f"{doc_type}_{language}_{sap}_{date.isoformat()}.pdf", None


def is_pdf(path):
    """True when the file really is a PDF. Some PDFs have a few bytes before
    the %PDF- marker, so the start is searched rather than compared."""
    try:
        with open(path, "rb") as f:
            return b"%PDF-" in f.read(1024)
    except OSError:
        return False


def existing_name(directory, name):
    """The file in `directory` with this name, ignoring case, or None."""
    if not directory.is_dir():
        return None
    wanted = name.lower()
    return next((p for p in directory.iterdir() if p.is_file() and p.name.lower() == wanted), None)


def prepare_pdfs(folders, log=print):
    """Processes the PDF sheet. Returns a stats dict, or None when the list
    or its PDF sheet is missing or empty."""
    path = sf.list_path(folders)
    if not path.exists():
        sf.make_template(folders)
        log(f"No list yet: {sf.LIST_NAME} has been created in {folders.supplier.name}. "
            f"Fill in its {sf.PDF_SHEET} sheet and try again.")
        return None

    if sf.upgrade_list(path):
        log(f"{sf.LIST_NAME} now has a {sf.PDF_SHEET} sheet. Fill it in and try again.")
        return None
    try:
        rows = read_pdf_list(path)
    except PermissionError:
        log(f"ERROR: {sf.LIST_NAME} is open in Excel and cannot be read")
        raise sf.ListInUse(f"{sf.LIST_NAME} is open in Excel.\n\n"
                           "Save it, close it in Excel and click 'Download PDFs' again. "
                           "Nothing has been changed.") from None
    if not rows:
        log(f"The {sf.PDF_SHEET} sheet of {sf.LIST_NAME} is empty - nothing to do.")
        return None

    folders.pdfs.mkdir(parents=True, exist_ok=True)
    log(f"{len(rows)} row(s) in the {sf.PDF_SHEET} sheet")

    # Every document to place: (row number, sap, type, language, year, month,
    # day, url, PG ID, SAP code it was filled down from or None). A variant
    # row without URL gets the documents of the rows of its PG ID just above
    # it, under its own SAP code (see supplier_files.fill_down).
    donors = sf.fill_down(
        rows, has_source=lambda r: bool(r[8]),
        ending_of=lambda r: (sf._text(r[3]).upper(), sf._text(r[4]).upper()))
    jobs = []
    filled = 0
    for number, sap, pg, doc_type, language, year, month, day, url in rows:
        if not url and number in donors:
            for donor in donors[number]:
                jobs.append((number, sap, *donor[3:9], pg, donor[1]))
            filled += 1
        else:
            jobs.append((number, sap, doc_type, language, year, month, day, url, pg, None))
    if filled:
        log(f"{filled} variant row(s) get the documents of their PG ID")

    stats = {"ok": 0, "skipped": 0, "failed": [], "moved": 0, "result_file": None}
    results = {}                 # row number -> [(kind, text, file name)]
    downloaded = {}              # url -> (temp file, error)
    placed = {}                  # lower-case name -> source that placed it this round
    rows_per_local = {}          # local file -> list of kinds of its rows
    # Local temp folder, not the synced person folder: see supplier_files.
    temp_dir = Path(tempfile.mkdtemp(prefix="ImageConverterSTEP_pdf_"))

    def record(number, name, kind, text, local=None):
        results.setdefault(number, []).append((kind, text, name or ""))
        if kind == "ok":
            stats["ok"] += 1
        elif kind == "skipped":
            stats["skipped"] += 1
        else:
            stats["failed"].append((number, text))
        if local is not None:
            rows_per_local.setdefault(local, []).append(kind)

    try:
        for number, sap, doc_type, language, year, month, day, source, pg, filled_down in jobs:
            label = f"row {number}"
            if not source and not filled_down and pg and not sf._text(doc_type):
                why = f"no URL, and no row of {pg} has one"
                record(number, None, "failed", f"Failed: {why}")
                log(f"ERROR {label}: {why}")
                continue
            name, why = doc_name(doc_type, language, sap, year, month, day)
            if name is None:
                record(number, None, "failed", f"Failed: {why}")
                log(f"ERROR {label}: {why}")
                continue
            if not source:
                record(number, name, "failed", "Failed: no URL")
                log(f"ERROR {label}: no URL for {name}")
                continue

            if name.lower() in placed:
                if placed[name.lower()] == source:
                    record(number, name, "skipped", "Skipped: repeated row")
                    log(f"DUPLICATE {label}: {name} is already on an earlier row")
                else:
                    record(number, name, "failed", f"Failed: {name} already comes from {placed[name.lower()]}")
                    log(f"ERROR {label}: {name} is also given to {placed[name.lower()]}")
                continue
            target_dir = sf.pdf_folder(folders.pdfs, *name.split("_")[:2])
            where = target_dir.relative_to(folders.pdfs.parent)   # PDF\Safety Data Sheet\NL
            existing = existing_name(target_dir, name)
            if existing is not None:
                record(number, name, "skipped", f"Skipped: {existing.name} already exists")
                log(f"NOTE {label}: {existing.name} is already in {where}, not overwritten")
                continue

            local = None
            if sf.is_url(source):
                if source not in downloaded:
                    temp = temp_dir / f"download_{len(downloaded) + 1}"
                    error = sf.download(source, temp)
                    downloaded[source] = (None if error else temp, error)
                origin, error = downloaded[source]
                if error:
                    record(number, name, "failed", f"Download failed: {error}")
                    log(f"ERROR {label}: download failed ({error}): {source}")
                    continue
            else:
                local = sf.find_local(folders, source)
                if local is None:
                    record(number, name, "failed", f"Not found in {folders.supplier.name}")
                    log(f"ERROR {label}: {source} not found in {folders.supplier.name}")
                    continue
                origin = local

            if not is_pdf(origin):
                record(number, name, "failed", "Failed: not a PDF", local)
                log(f"ERROR {label}: {source} - not a PDF, not placed")
                continue

            target = target_dir / name
            try:
                # Normally there already: every person's PDF folder has the
                # full structure. Made here for a type or language it lacks.
                target_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(origin, target)
            except Exception as e:
                record(number, name, "failed", f"Failed: {e}", local)
                log(f"ERROR {label}: cannot write {name}: {e}")
                continue
            placed[name.lower()] = source
            record(number, name, "ok",
                   f"OK ({where}" + (f"; from {filled_down}, {pg})" if filled_down else ")"), local)
            short = source if len(source) <= 60 else "…" + source[-59:]
            log(f"OK: {short} -> {where}\\{name}")
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    for local, kinds in rows_per_local.items():
        if all(k == "ok" for k in kinds) and local.exists():
            try:
                folders.supplier_done.mkdir(parents=True, exist_ok=True)
                shutil.move(str(local), str(unique_target(folders.supplier_done, local.name)))
                stats["moved"] += 1
            except Exception as e:
                log(f"ERROR moving {local.name} to DONE: {e}")

    stats["result_file"] = sf.write_results(
        path, rows, {n: sf.combine_results(e) for n, e in results.items()}, log,
        sheet=lambda wb: wb[sf.PDF_SHEET], column=sf.PDF_RESULT_COLUMN, headers=sf.PDF_HEADERS)

    log("")
    log(f"Done: {stats['ok']} PDF(s) placed in {folders.pdfs.parent.name}\\{folders.pdfs.name}, "
        f"{stats['skipped']} skipped, {len(stats['failed'])} failed")
    if stats["moved"]:
        log(f"  {stats['moved']} supplier file(s) moved to "
            f"{folders.supplier.name}\\{folders.supplier_done.name}")
    return stats
