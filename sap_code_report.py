"""
Creates an Excel report on the images in 1_Converted_images/.

From a file name such as "13225447_d2.jpg", the SAP code "13225447" and the
variant "_d2" are extracted. A name without a _d suffix is the main image.

Ported from sap_code_report.py in the new-person template; the sheets and
rules are identical, paths come from a Folders object and messages go through
`log`.

The report covers THE CURRENT ROUND. 1_Converted_images/ only contains what
has not been zipped yet; zipping then moves the files to 5_Uploaded/.
The Overview sheet also shows how much was already uploaded in earlier
rounds, so you have both figures side by side.

The report contains six sheets:

  Overview   - summary of this round, the cumulative total from 5_Uploaded/,
               how many SAP codes are missing a main image or have a gap
               in the series, and how many images break the asset guidelines.
  Warnings   - every warning of this round: one row per file with a problem,
               one column per kind of check, plus missing images per SAP code.
  Matrix     - one row per SAP code, one column per variant (main image, _d1,
               _d2, ...) with an X where the image exists. This shows at a
               glance which detail image is missing.
  Guidelines - per image: size, dpi, colour mode, how much of the picture the
               product fills, and what breaks the Lyreco Asset Guidelines
               (see asset_guidelines.py).
  SAP codes  - the plain list of unique SAP codes, without .jpg and without
               the _d suffix, ready to copy and compare after uploading.
  Files      - all file names with their SAP code and variant.

SAP codes are written as text so Excel does not strip any leading zeros.
"""

import re
import time
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import asset_guidelines as ag

# "13225447_d2" -> SAP code 13225447, number 2. Case sensitivity is turned off
# so _D2 is recognized as well.
DETAIL_PATTERN = re.compile(r"^(?P<sap_code>.+?)_d(?P<number>\d+)$", re.IGNORECASE)

MAIN_IMAGE = "main image"

HEADER_FONT = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
ERROR_FONT = Font(color="C00000", bold=True)


def sort_key(sap_code):
    """Sorts numeric SAP codes by value, with the rest alphabetically after them."""
    return (0, int(sap_code), "") if sap_code.isdigit() else (1, 0, sap_code)


def collect(directory):
    """Groups the .jpg files per SAP code.

    Returns (files, per_sap_code), where per_sap_code is a dict of
    SAP code -> {variant: file name}.
    """
    files = sorted(directory.glob("*.jpg"))
    per_sap_code = defaultdict(dict)

    for path in files:
        match = DETAIL_PATTERN.match(path.stem)
        if match:
            sap_code = match.group("sap_code")
            # via int() so _d01 and _d1 count as the same variant
            variant = f"_d{int(match.group('number'))}"
        else:
            sap_code = path.stem
            variant = MAIN_IMAGE
        per_sap_code[sap_code][variant] = path.name

    return files, per_sap_code


def missing_details(variants, highest):
    """Returns the detail numbers missing between _d1 and the highest number.

    If a SAP code has _d1 and _d3 but no _d2, an image got lost along the way.
    That is exactly what you want to be able to find after uploading.
    """
    present = {
        int(v[2:]) for v in variants if v != MAIN_IMAGE
    }
    if not present:
        return []
    return [n for n in range(1, highest + 1) if n not in present]


def set_header(sheet, columns):
    for column_nr, title in enumerate(columns, start=1):
        cell = sheet.cell(row=1, column=column_nr, value=title)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"


def set_widths(sheet, widths):
    for column_nr, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(column_nr)].width = width


def cumulative_rows(uploaded_dir):
    """Counts what has already been zipped and uploaded in earlier rounds.

    If 5_Uploaded/ does not exist yet, this is the first round and a
    cumulative figure has no meaning.
    """
    if not uploaded_dir.is_dir():
        return [("No earlier round yet", f"{uploaded_dir.name}/ does not exist yet")]

    _, earlier = collect(uploaded_dir)
    if not earlier:
        return [("No earlier round yet", f"{uploaded_dir.name}/ is empty")]

    return [
        (f"Jpg files in {uploaded_dir.name}/", sum(len(v) for v in earlier.values())),
        (f"Unique SAP codes in {uploaded_dir.name}/", len(earlier)),
    ]


def guideline_rows(checks):
    """Overview rows for the asset guideline check: one per kind of problem."""
    counts = ag.count_by_kind(checks)
    flagged = sum(1 for c in checks if c.problems)
    return [("", ""), ("ASSET GUIDELINES", ""),
            ("Images with at least one problem", flagged)] + [
        (f"Images {label}", counts[kind]) for kind, label in ag.KINDS.items()
    ]


def sheet_overview(wb, directory, uploaded_dir, files, per_sap_code, max_detail, checks):
    sheet = wb.active
    sheet.title = "Overview"

    without_main_image = [
        s for s, v in per_sap_code.items() if MAIN_IMAGE not in v
    ]
    without_details = [
        s for s, v in per_sap_code.items() if set(v) == {MAIN_IMAGE}
    ]
    with_gaps = [
        s for s, v in per_sap_code.items()
        if missing_details(v, max(
            (int(x[2:]) for x in v if x != MAIN_IMAGE), default=0
        ))
    ]

    sap_code_count = len(per_sap_code)
    average = len(files) / sap_code_count if sap_code_count else 0

    rows = [
        ("Report created on", time.strftime("%d-%m-%Y %H:%M")),
        ("Source folder", str(directory)),
        ("", ""),
        ("THIS ROUND", ""),
        ("Number of jpg files", len(files)),
        ("Unique SAP codes", sap_code_count),
        ("Average number of images per SAP code", round(average, 1)),
        ("Highest detail number", f"_d{max_detail}" if max_detail else "none"),
        ("", ""),
        ("ALREADY UPLOADED EARLIER", ""),
    ] + cumulative_rows(uploaded_dir) + [
        ("", ""),
        ("CHECKS", ""),
        ("SAP codes without main image", len(without_main_image)),
        ("SAP codes without detail images", len(without_details)),
        ("SAP codes with a gap in the series", len(with_gaps)),
    ] + guideline_rows(checks)

    for row_nr, (label, value) in enumerate(rows, start=1):
        label_cell = sheet.cell(row=row_nr, column=1, value=label)
        # Section headers (uppercase label, no value) get a shaded bar
        is_section = bool(label) and value == "" and label.isupper()
        if is_section:
            label_cell.font = HEADER_FONT
            label_cell.fill = HEADER_FILL
            sheet.cell(row=row_nr, column=2).fill = HEADER_FILL

        cell = sheet.cell(row=row_nr, column=2, value=value)
        # Color the check rows red as soon as they are not zero
        if isinstance(value, int) and value and label.startswith("SAP codes without main image"):
            cell.font = ERROR_FONT
        if isinstance(value, int) and value and label.startswith("SAP codes with a gap"):
            cell.font = ERROR_FONT
        if isinstance(value, int) and value and label.startswith("Images "):
            cell.font = ERROR_FONT

    row = len(rows) + 2
    if without_main_image or with_gaps:
        sheet.cell(row=row, column=1, value="Points of attention").font = HEADER_FONT
        row += 1
        for sap_code in sorted(without_main_image, key=sort_key):
            sheet.cell(row=row, column=1, value=sap_code).number_format = "@"
            sheet.cell(row=row, column=2, value="no main image")
            row += 1
        for sap_code in sorted(with_gaps, key=sort_key):
            variants = per_sap_code[sap_code]
            highest = max(int(x[2:]) for x in variants if x != MAIN_IMAGE)
            missing = missing_details(variants, highest)
            sheet.cell(row=row, column=1, value=sap_code).number_format = "@"
            sheet.cell(
                row=row, column=2,
                value="missing: " + ", ".join(f"_d{n}" for n in missing),
            )
            row += 1

    set_widths(sheet, [38, 70])


def sheet_matrix(wb, per_sap_code, max_detail):
    sheet = wb.create_sheet("Matrix")

    variants = [MAIN_IMAGE] + [f"_d{n}" for n in range(1, max_detail + 1)]
    set_header(sheet, ["SAP code"] + variants + ["Number of images", "Remark"])

    for row_nr, sap_code in enumerate(sorted(per_sap_code, key=sort_key), start=2):
        present = per_sap_code[sap_code]

        cell = sheet.cell(row=row_nr, column=1, value=sap_code)
        cell.number_format = "@"

        for column_nr, variant in enumerate(variants, start=2):
            if variant in present:
                box = sheet.cell(row=row_nr, column=column_nr, value="X")
                box.alignment = Alignment(horizontal="center")

        count_column = len(variants) + 2
        sheet.cell(row=row_nr, column=count_column, value=len(present)).alignment = (
            Alignment(horizontal="center")
        )

        remarks = []
        if MAIN_IMAGE not in present:
            remarks.append("no main image")
        highest = max((int(x[2:]) for x in present if x != MAIN_IMAGE), default=0)
        missing = missing_details(present, highest)
        if missing:
            remarks.append("missing: " + ", ".join(f"_d{n}" for n in missing))
        if remarks:
            box = sheet.cell(row=row_nr, column=count_column + 1,
                             value="; ".join(remarks))
            box.font = ERROR_FONT

    last_column = get_column_letter(len(variants) + 3)
    sheet.auto_filter.ref = f"A1:{last_column}{sheet.max_row}"
    set_widths(sheet, [14, 12] + [7] * max_detail + [17, 40])


def sheet_sap_codes(wb, per_sap_code):
    sheet = wb.create_sheet("SAP codes")
    set_header(sheet, ["SAP code", "Number of images"])

    for row_nr, sap_code in enumerate(sorted(per_sap_code, key=sort_key), start=2):
        sheet.cell(row=row_nr, column=1, value=sap_code).number_format = "@"
        sheet.cell(row=row_nr, column=2, value=len(per_sap_code[sap_code]))

    sheet.auto_filter.ref = f"A1:B{sheet.max_row}"
    set_widths(sheet, [16, 18])


def sheet_files(wb, files):
    sheet = wb.create_sheet("Files")
    set_header(sheet, ["File name", "SAP code", "Variant"])

    for row_nr, path in enumerate(files, start=2):
        match = DETAIL_PATTERN.match(path.stem)
        if match:
            sap_code = match.group("sap_code")
            variant = f"_d{int(match.group('number'))}"
        else:
            sap_code = path.stem
            variant = MAIN_IMAGE

        sheet.cell(row=row_nr, column=1, value=path.name)
        sheet.cell(row=row_nr, column=2, value=sap_code).number_format = "@"
        sheet.cell(row=row_nr, column=3, value=variant)

    sheet.auto_filter.ref = f"A1:C{sheet.max_row}"
    set_widths(sheet, [30, 16, 14])


# The Warnings sheet's columns after SAP code and File name: one per kind of
# check, so each file is one row and a column can be filtered on its own.
# Too small and too large share the Size column; they cannot both happen.
WARNING_COLUMNS = ["Size", "Product fill", "DPI", "Format", "Naming", "Check by eye",
                   "Missing images"]
CHECK_COLUMN = {
    "small": "Size", "large": "Size", "fill": "Product fill", "dpi": "DPI",
    "format": "Format", "name": "Naming", "eye": "Check by eye",
}


def sap_code_of(stem):
    match = DETAIL_PATTERN.match(stem)
    return match.group("sap_code") if match else stem


def sheet_warnings(wb, per_sap_code, checks):
    """Every warning of this round on one sheet: one row per file with a
    problem, one column per kind of check. Missing images belong to a SAP
    code rather than a file, so they get a row of their own without a file
    name. This is the to-do list; the other sheets hold the full picture."""
    sheet = wb.create_sheet("Warnings", 1)
    set_header(sheet, ["SAP code", "File name"] + WARNING_COLUMNS)

    rows = []   # (sap_code, file name, {column: message})
    for sap_code, variants in per_sap_code.items():
        missing = []
        if MAIN_IMAGE not in variants:
            missing.append("no main image")
        highest = max((int(x[2:]) for x in variants if x != MAIN_IMAGE), default=0)
        gaps = missing_details(variants, highest)
        if gaps:
            missing.append("missing: " + ", ".join(f"_d{n}" for n in gaps))
        if missing:
            rows.append((sap_code, "", {"Missing images": "; ".join(missing)}))
    for c in checks:
        if c.problems:
            stem = c.name.rsplit(".", 1)[0]
            rows.append((sap_code_of(stem), c.name,
                         {CHECK_COLUMN[kind]: message for kind, message in c.problems.items()}))

    if not rows:
        sheet.cell(row=2, column=1, value="No warnings: everything complies.")
    for row_nr, (sap_code, name, problems) in enumerate(
            sorted(rows, key=lambda r: (sort_key(r[0]), r[1])), start=2):
        sheet.cell(row=row_nr, column=1, value=sap_code).number_format = "@"
        sheet.cell(row=row_nr, column=2, value=name)
        for column_nr, column in enumerate(WARNING_COLUMNS, start=3):
            if column in problems:
                sheet.cell(row=row_nr, column=column_nr,
                           value=problems[column]).font = ERROR_FONT

    sheet.freeze_panes = "C2"   # SAP code and file name stay in view
    last_column = get_column_letter(len(WARNING_COLUMNS) + 2)
    sheet.auto_filter.ref = f"A1:{last_column}{sheet.max_row}"
    set_widths(sheet, [14, 22, 20, 28, 20, 26, 30, 40, 26])


def sheet_guidelines(wb, checks):
    """One row per image with its measurements; problems in red. Sorted with
    the problem images first, since those are what people open it for."""
    sheet = wb.create_sheet("Guidelines")
    set_header(sheet, ["File name", "Width", "Height", "Longest side", "DPI",
                       "Colour mode", "Product fill", "Problems"])

    ordered = sorted(checks, key=lambda c: (not c.problems, c.name))
    for row_nr, c in enumerate(ordered, start=2):
        sheet.cell(row=row_nr, column=1, value=c.name)
        sheet.cell(row=row_nr, column=2, value=c.width)
        sheet.cell(row=row_nr, column=3, value=c.height)
        longest = sheet.cell(row=row_nr, column=4, value=c.longest)
        dpi = sheet.cell(row=row_nr, column=5, value=c.dpi or "unknown")
        sheet.cell(row=row_nr, column=6, value=c.mode)
        fill = sheet.cell(row=row_nr, column=7,
                          value="not measured" if c.fill is None else round(c.fill, 2))
        if c.fill is not None:
            fill.number_format = "0%"
        if c.problems:
            sheet.cell(row=row_nr, column=8,
                       value="; ".join(c.problems.values())).font = ERROR_FONT
        if "small" in c.problems or "large" in c.problems:
            longest.font = ERROR_FONT
        if "dpi" in c.problems:
            dpi.font = ERROR_FONT
        if "fill" in c.problems:
            fill.font = ERROR_FONT

    sheet.auto_filter.ref = f"A1:H{sheet.max_row}"
    set_widths(sheet, [30, 8, 8, 13, 8, 13, 13, 70])


def create_report(folders, log=print, checks=None):
    """Writes the report next to the numbered folders. Returns its path, or
    None when there is nothing to report on.

    `checks` are the asset guideline results for the same folder; the app
    passes them in because it also uses them for its warning. Without them
    the check runs here."""
    directory = folders.converted
    if not directory.is_dir():
        log(f"Report skipped: folder not found: {directory.name}")
        return None

    files, per_sap_code = collect(directory)
    if not files:
        log(f"Report skipped: no .jpg files in {directory.name}")
        return None

    max_detail = max(
        (int(v[2:]) for variants in per_sap_code.values()
         for v in variants if v != MAIN_IMAGE),
        default=0,
    )

    if checks is None:
        checks = ag.check_folder(directory)

    wb = Workbook()
    sheet_overview(wb, directory, folders.uploaded, files, per_sap_code, max_detail, checks)
    sheet_matrix(wb, per_sap_code, max_detail)
    sheet_guidelines(wb, checks)
    sheet_warnings(wb, per_sap_code, checks)
    sheet_sap_codes(wb, per_sap_code)
    sheet_files(wb, files)

    timestamp = time.strftime("%Y%m%d_%H%M%S")
    report_path = folders.images / f"SAP_code_report_{timestamp}.xlsx"
    wb.save(report_path)

    log(f"Report: {report_path.name}")
    log(f"  unique SAP codes : {len(per_sap_code)}")
    log(f"  jpg files        : {len(files)}")
    return report_path


def latest_report(folders):
    """The most recent report in the Images folder, or None."""
    reports = sorted(folders.images.glob("SAP_code_report_*.xlsx"))
    return reports[-1] if reports else None
