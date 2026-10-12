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
"""

import shutil
import zipfile
from math import ceil

BATCH_SIZE = 400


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
            log(f"NOTE: there are already {len(existing)} zip part(s) in {folders.zips.name}.")
            log("Parts from a previous round may remain because the name contains the total.")
            log("Tick 'Delete old zip files first' to remove them, or move uploaded ones to DONE.")

    total_batches = ceil(len(all_files) / batch_size)
    log(f"{len(all_files)} files -> {total_batches} zip part(s) of max {batch_size}")

    created = []
    for i in range(total_batches):
        # Determine which files belong to this batch part
        batch_files = all_files[i * batch_size:(i + 1) * batch_size]

        # The file name contains the part number and the total number of parts
        # for clarity during handover
        zip_path = folders.zips / f"{base_name}_part{i + 1}_of_{total_batches}.zip"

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


def waiting_zips(folders):
    """The zip files in 3_ZIP_uploads_STEP/ that have not been moved to DONE."""
    return sorted(folders.zips.glob("*.zip")) if folders.zips.is_dir() else []


def move_zips_to_done(folders, names=None, log=print):
    """Moves zips from 3_ZIP_uploads_STEP/ to its DONE/ subfolder.

    `names` limits it to those file names, because parts of one round are
    often uploaded at different moments; None moves them all. A zip with the
    same name already in DONE/ is an earlier upload of the same part name; the
    new one replaces it.
    """
    zips = waiting_zips(folders)
    if names is not None:
        wanted = set(names)
        zips = [z for z in zips if z.name in wanted]
    if not zips:
        log(f"No zip files in {folders.zips.name} to move.")
        return 0
    folders.zips_done.mkdir(parents=True, exist_ok=True)
    for z in zips:
        target = folders.zips_done / z.name
        if target.exists():
            target.unlink()
        shutil.move(str(z), str(target))
        log(f"Moved to DONE: {z.name}")
    log(f"{len(zips)} zip file(s) moved to {folders.zips.name}\\{folders.zips_done.name}")
    return len(zips)
