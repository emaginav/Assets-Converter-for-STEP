"""
Zips the images from 1_Converted_images/ into parts of 400 files and writes
them to 3_ZIP_uploads_STEP/, ready for upload.

Ported from ZIP_file_400.py in the new-person template; same rules, with paths
from a Folders object and messages through `log`.

Afterwards the zipped files are moved to 5_Uploaded/. This way
1_Converted_images/ always contains only the CURRENT round, and the next batch
does not re-zip everything you have already uploaded.

Files are only moved once all zips have been written without errors. If
something goes wrong, 1_Converted_images/ is left untouched so you can simply
run it again.

Supplier PDFs with their full STEP name can be imported into STEP the same
way: batch_zip_pdfs() zips every one still in a language folder under PDF/
into PDF/ZIP/, and moves each file to the DONE folder next to it. PDFs named
by SAP code only (RPA transfer) are dragged one by one and never zipped.
"""

import datetime
import shutil
import zipfile
from math import ceil

import supplier_pdfs as sp

BATCH_SIZE = 400


def round_stamp():
    """Date and time for the end of every zip name of one round, e.g.
    2026-12-02_143005. Without it each round had the same names
    (`..._part1_of_1.zip`), so a new round overwrote a zip still waiting for
    upload, and moving it to DONE overwrote the earlier upload there: two
    different zips, one of them lost. Seconds, so two rounds in one minute
    still differ; all parts of one round share it."""
    return datetime.datetime.now().strftime("%Y-%m-%d_%H%M%S")


def free_zip_path(directory, stem, also_in=()):
    """`directory/stem.zip`, or `stem_2.zip`, `_3`... when that name is already
    taken there or in one of `also_in` (the DONE folder): never overwrite a
    zip, even when two rounds fall in the same second."""
    path, n = directory / f"{stem}.zip", 2
    while path.exists() or any((d / path.name).exists() for d in also_in):
        path, n = directory / f"{stem}_{n}.zip", n + 1
    return path


def move_to_uploaded(files, folders, log):
    """Moves the zipped files to 5_Uploaded/.

    If a file with the same name already exists there, it is an older version
    of the same SAP code. It gets overwritten: the most recently uploaded
    version belongs in the archive. The originals are kept in
    4_Converted_Done/ either way.
    """
    folders.uploaded.mkdir(parents=True, exist_ok=True)

    moved = 0
    replaced = 0
    failed = []

    for path in files:
        target = folders.uploaded / path.name
        try:
            if target.exists():
                target.unlink()
                replaced += 1
            shutil.move(str(path), str(target))
            moved += 1
        except Exception as e:
            failed.append((path.name, str(e)))
            log(f"ERROR moving {path.name}: {e}")

    log(f"{moved} file(s) moved to {folders.uploaded.name}")
    if replaced:
        log(f"  of which {replaced} replaced an older version in the archive")
    if failed:
        log(f"  {len(failed)} file(s) could not be moved")

    return moved


def batch_zip_files(folders, batch_size=BATCH_SIZE, clean=False, keep=False, log=print):
    """Creates the zip parts. Returns the list of zip paths created."""
    base_name = f"Converted_images_{folders.person_name()}"

    # Skip .zip so previously created zips are not zipped again
    all_files = sorted(
        f for f in folders.converted.iterdir()
        if f.is_file() and f.suffix.lower() != ".zip"
    ) if folders.converted.is_dir() else []

    if not all_files:
        log(f"No files found in {folders.converted.name} - nothing to zip.")
        log("Convert images first, or check 5_Uploaded for what has already been zipped.")
        return []

    folders.zips.mkdir(parents=True, exist_ok=True)

    existing = sorted(folders.zips.glob(f"{base_name}_part*.zip"))
    if existing:
        if clean:
            for old in existing:
                old.unlink()
            log(f"{len(existing)} old zip part(s) deleted from {folders.zips.name}")
        else:
            log(f"NOTE: there are already {len(existing)} zip part(s) in {folders.zips.name} "
                "from an earlier round; they are kept.")
            log("Move the uploaded ones to DONE, or tick 'Delete old zip files first'.")

    total_batches = ceil(len(all_files) / batch_size)
    stamp = round_stamp()
    log(f"{len(all_files)} files -> {total_batches} zip part(s) of max {batch_size}")

    created = []
    for i in range(total_batches):
        # Determine which files belong to this batch part
        batch_files = all_files[i * batch_size:(i + 1) * batch_size]

        # The file name contains the part number and the total number of parts
        # for clarity during handover, and the round's date and time last so
        # no earlier zip is overwritten (see round_stamp).
        zip_path = free_zip_path(folders.zips,
                                 f"{base_name}_part{i + 1}_of_{total_batches}_{stamp}",
                                 also_in=(folders.zips_done,))

        # ZIP_DEFLATED = compressed format (smaller than ZIP_STORED)
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
            for file_path in batch_files:
                # Store without folder structure: file name only
                zipf.write(file_path, file_path.name)

        size_mb = zip_path.stat().st_size / (1024 * 1024)
        log(f"Created: {zip_path.name} ({len(batch_files)} files, {size_mb:.1f} MB)")
        created.append(zip_path)

    log(f"Done - {total_batches} zip file(s) in {folders.zips.name}")

    # Only move once all zips have been written. If anything above went
    # wrong, an exception has already stopped us and 1_Converted_images/ is
    # still fully ready for another attempt.
    if keep:
        log(f"Files stay in {folders.converted.name} (zip only).")
    else:
        move_to_uploaded(all_files, folders, log)

    return created


def batch_zip_pdfs(folders, batch_size=BATCH_SIZE, log=print):
    """Zips every PDF with a full STEP name in the language folders under PDF/
    into PDF/ZIP/, at most `batch_size` per zip, then moves each file to the
    DONE folder of its own language folder. Returns the zip paths created."""
    files, other = [], []
    for d in sp.language_folders(folders):
        for p in sorted(d.iterdir()):
            if p.is_file() and p.suffix.lower() == ".pdf":
                (files if sp.STEP_NAME.match(p.name) else other).append(p)
    for p in other:
        # A SAP-code name (RPA transfer) or a name of its own: STEP would not
        # know what the document is.
        log(f"NOTE: {p.relative_to(folders.pdfs.parent)} has no STEP name, not zipped")
    if not files:
        log(f"No PDFs with a STEP name in {folders.pdfs.name} - nothing to zip.")
        return []

    folders.pdf_zips.mkdir(parents=True, exist_ok=True)
    folders.pdf_zips_done.mkdir(parents=True, exist_ok=True)
    # Date and time at the end, as the image zips: the PDFs are already in
    # DONE once zipped, so overwriting a zip that is still waiting for upload
    # would lose them from the upload without anyone noticing.
    base_name = f"PDF_{folders.person_name()}"
    stamp = round_stamp()
    total_batches = ceil(len(files) / batch_size)
    log(f"{len(files)} PDF(s) -> {total_batches} zip part(s) of max {batch_size}")

    created = []
    for i in range(total_batches):
        batch_files = files[i * batch_size:(i + 1) * batch_size]
        zip_path = free_zip_path(folders.pdf_zips,
                                 f"{base_name}_part{i + 1}_of_{total_batches}_{stamp}",
                                 also_in=(folders.pdf_zips_done,))
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
            for file_path in batch_files:
                # Flat, as the image zips: the name says type and language.
                zipf.write(file_path, file_path.name)
        size_mb = zip_path.stat().st_size / (1024 * 1024)
        log(f"Created: {zip_path.name} ({len(batch_files)} files, {size_mb:.1f} MB)")
        created.append(zip_path)

    # Only once every zip is written, as with the images.
    moved, replaced = 0, 0
    for p in files:
        done = p.parent / sp.fl.PDFS_DONE
        target = done / p.name
        try:
            done.mkdir(exist_ok=True)
            if target.exists():
                # An earlier upload of the same document: the newest one
                # belongs in DONE, as in 5_Uploaded.
                target.unlink()
                replaced += 1
            shutil.move(str(p), str(target))
            moved += 1
        except Exception as e:
            log(f"ERROR moving {p.name} to DONE: {e}")
    log(f"Done - {total_batches} zip file(s) in {folders.pdfs.name}\\{folders.pdf_zips.name}; "
        f"{moved} PDF(s) moved to the DONE folder next to them")
    if replaced:
        log(f"  of which {replaced} replaced an older version in DONE")
    return created


def waiting_zips(folders):
    """The zip files still to upload: those in 3_ZIP_uploads_STEP/ and in
    PDF/ZIP/ that have not been moved to DONE."""
    return [z for directory in (folders.zips, folders.pdf_zips) if directory.is_dir()
            for z in sorted(directory.glob("*.zip"))]


def move_zips_to_done(folders, names=None, log=print):
    """Moves zips from 3_ZIP_uploads_STEP/ and PDF/ZIP/ to the DONE/ folder
    next to them.

    `names` limits it to those file names, because parts of one round are
    often uploaded at different moments; None moves them all. A zip with the
    same name already in DONE/ (made before names had a time in them) is a
    different zip: the moved one gets _2, _3... instead of replacing it.
    """
    zips = waiting_zips(folders)
    if names is not None:
        wanted = set(names)
        zips = [z for z in zips if z.name in wanted]
    if not zips:
        log("No zip files to move.")
        return 0
    for z in zips:
        done = folders.zips_done if z.parent == folders.zips else folders.pdf_zips_done
        done.mkdir(parents=True, exist_ok=True)
        target = free_zip_path(done, z.stem)
        shutil.move(str(z), str(target))
        log(f"Moved to DONE: {target.name}")
    log(f"{len(zips)} zip file(s) moved to DONE")
    return len(zips)
