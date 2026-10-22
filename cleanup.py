"""
Empties the backup and DONE folders when the user decides they may go, to
free space on SharePoint or on their own computer.

Everything the tool moves aside instead of deleting ends up in one of these
folders, and nothing ever empties them, so over months they grow to many GB.
Whether they are still needed is the user's call, never the tool's: this
module only runs on a button, for the folders that were ticked. The folders
themselves stay, only what is in them goes. Files are deleted, not moved to
the Recycle Bin: the point is to free space. In a synced Teams folder,
SharePoint's own recycle bin still has them for a while.

Images and PDFs are separate processes, so they are cleaned up separately.
0_Supplier_Downloads/DONE holds the supplier originals of both; the images
group takes everything in it except the .pdf files, the PDF group only those.
"""

import shutil

import folders as fl
import supplier_pdfs as sp

IMAGES, PDFS = "images", "pdfs"

# desktop.ini is Windows' and OneDrive's, not ours; deleting it only makes
# Explorer show the folder differently.
KEEP = {"desktop.ini"}

# (key, group, label) of everything that can be emptied, in the order the
# window shows them.
LABELS = [
    ("converted_done", IMAGES, f"{fl.CONVERTED_DONE} (originals after converting)"),
    ("uploaded", IMAGES, f"{fl.UPLOADED} (archive of zipped images)"),
    ("zips_done", IMAGES, f"{fl.ZIPS}\\{fl.ZIPS_DONE} (uploaded image zips)"),
    ("supplier_images", IMAGES,
     f"{fl.SUPPLIER}\\{fl.SUPPLIER_DONE}, images only (supplier originals already used)"),
    ("pdf_done", PDFS, f"{fl.PDFS}\\…\\{fl.PDFS_DONE} (documents already zipped or transferred)"),
    ("pdf_zips_done", PDFS, f"{fl.PDFS}\\{fl.PDF_ZIPS}\\{fl.PDF_ZIPS_DONE} (uploaded PDF zips)"),
    ("supplier_pdfs", PDFS,
     f"{fl.SUPPLIER}\\{fl.SUPPLIER_DONE}, PDFs only (supplier originals already used)"),
]


def _is_pdf(p):
    return p.suffix.lower() == ".pdf"


def targets(folders):
    """[(key, group, label, [folders], which)] for LABELS. `which` picks the
    files to delete in those folders, or is None for everything. The PDF DONE
    folders are one choice: there is one per language folder, dozens in all."""
    paths = {
        "converted_done": ([folders.converted_done], None),
        "uploaded": ([folders.uploaded], None),
        "zips_done": ([folders.zips_done], None),
        "supplier_images": ([folders.supplier_done], lambda p: not _is_pdf(p)),
        "pdf_done": ([d / fl.PDFS_DONE for d in sp.language_folders(folders)], None),
        "pdf_zips_done": ([folders.pdf_zips_done], None),
        "supplier_pdfs": ([folders.supplier_done], _is_pdf),
    }
    return [(key, group, label, *paths[key]) for key, group, label in LABELS]


def _entries(directories, which=None):
    """What is directly in `directories`, except KEEP; with `which`, only the
    files it accepts (a sub folder then stays)."""
    for d in directories:
        if d.is_dir():
            for p in d.iterdir():
                if p.name.lower() in KEEP:
                    continue
                if which is None or (p.is_file() and which(p)):
                    yield p


def _usage_of(p):
    """(files, bytes) of one file or folder."""
    if p.is_file():
        return 1, p.stat().st_size
    count = size = 0
    for f in p.rglob("*"):
        if f.is_file():
            count += 1
            size += f.stat().st_size
    return count, size


def usage(directories, which=None):
    """(number of files, bytes) that emptying would delete."""
    count = size = 0
    for p in _entries(directories, which):
        try:
            n, s = _usage_of(p)
            count += n
            size += s
        except OSError:
            pass
    return count, size


def human_size(size):
    for unit in ("bytes", "KB", "MB"):
        if size < 1024:
            return f"{size:.0f} {unit}" if unit == "bytes" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"


def empty(folders, keys, log=print):
    """Deletes what is in the folders of `keys` (see targets), keeping the
    folders. Returns (files deleted, bytes freed, number that failed)."""
    deleted = freed = failed = 0
    for key, _group, label, directories, which in targets(folders):
        if key not in keys:
            continue
        n = size = 0
        for d in directories:
            # Only ever inside the chosen person folder; the paths come from
            # Folders, this is a last check against a wrong one.
            if folders.images.parent not in d.parents:
                continue
            for p in list(_entries([d], which)):
                try:
                    files, nbytes = _usage_of(p)
                    if p.is_dir():
                        shutil.rmtree(p)
                    else:
                        p.unlink()
                    n += files
                    size += nbytes
                except OSError as e:
                    failed += 1
                    log(f"ERROR: cannot delete {p.name} in {d.name}: {e}")
        log(f"Emptied {label.split(' (')[0]}: {n} file(s), {human_size(size)}")
        deleted += n
        freed += size
    log(f"Done - {deleted} file(s) deleted, {human_size(freed)} freed"
        + (f", {failed} could not be deleted" if failed else ""))
    return deleted, freed, failed
