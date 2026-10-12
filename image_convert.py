"""
Converts all .avif, .png and .webp files from 2_Image_Downloads/ to .jpg with
a white background (instead of transparency), at maximum quality and without
changing the resolution. Existing .jpg files are simply copied along. The
result goes into 1_Converted_images/.

Ported from convert_to_jpg.py in the new-person template. The rules are the
same; the difference is that paths come in as a Folders object and messages go
to a `log` function, so the app can show them in its window.

If there is anything to process, a zip backup of the source folder is made
first. If 2_Image_Downloads/ is empty, nothing happens and no backup is made.

After successful processing, the original file is moved from
2_Image_Downloads/ to 4_Converted_Done/. This leaves 2_Image_Downloads/ empty
so you can fill it again with new images without previous images being
processed again. Files that FAILED stay in 2_Image_Downloads/ so you can
check them or try again.

If the same SAP code is downloaded again and a .jpg of it already exists, the
new version WINS: it overwrites the existing one. The previous originals are
kept in 4_Converted_Done/.

If several versions exist for the same file name (e.g. both "13225447.jpg"
and "13225447.avif"), only the .jpg version is used; the other version(s) are
skipped and logged as duplicates.
"""

import shutil
import time
import zipfile
from pathlib import Path

from PIL import Image, ImageOps

try:
    # Registers AVIF support with older Pillow versions (pip install
    # pillow-avif-plugin). Pillow 11.3+ handles AVIF on its own, which is what
    # the built exe uses.
    import pillow_avif  # noqa: F401
except ImportError:
    pass

AVIF_SUPPORTED = ".avif" in Image.registered_extensions()

JPEG_QUALITY = 100

SUPPORTED_CONVERT_EXTS = {".avif", ".png", ".webp"}
COPY_EXTS = {".jpg", ".jpeg"}
IMAGE_EXTS = SUPPORTED_CONVERT_EXTS | COPY_EXTS

# If several source files exist for the same file name (e.g. both
# "13225447.jpg" and "13225447.avif"), this order determines which single
# version is used: an existing .jpg always takes priority (it is copied, not
# recompressed), followed by .png, .webp and .avif.
EXTENSION_PRIORITY = [".jpg", ".jpeg", ".png", ".webp", ".avif"]


def make_backup(folders, log):
    timestamp = time.strftime("%Y%m%d_%H%M%S")
    backup_zip = folders.images / f"Images_backup_{timestamp}.zip"
    log(f"Creating backup: {backup_zip.name} ...")

    files_to_backup = [p for p in folders.downloads.iterdir() if p.is_file()]

    with zipfile.ZipFile(backup_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        for src_path in files_to_backup:
            zf.write(src_path, arcname=src_path.name)

    log(f"Backup done ({len(files_to_backup)} files)")


def has_transparency(img):
    if img.mode in ("RGBA", "LA"):
        return True
    if img.mode == "P" and "transparency" in img.info:
        return True
    return False


def convert_to_white_jpg(src_path, dst_path):
    with Image.open(src_path) as opened:
        img = ImageOps.exif_transpose(opened)

        icc_profile = img.info.get("icc_profile")
        dpi = img.info.get("dpi")

        if has_transparency(img):
            img = img.convert("RGBA")
            background = Image.new("RGB", img.size, (255, 255, 255))
            background.paste(img, mask=img.split()[-1])
            rgb_img = background
        else:
            rgb_img = img.convert("RGB")

        save_kwargs = {
            "quality": JPEG_QUALITY,
            "subsampling": 0,
            "optimize": True,
        }
        if icc_profile:
            save_kwargs["icc_profile"] = icc_profile
        if dpi:
            save_kwargs["dpi"] = dpi

        rgb_img.save(dst_path, "JPEG", **save_kwargs)


def unique_target(directory, filename):
    """Returns a path in `directory` that does not exist yet.

    If 4_Converted_Done/ already contains a file with the same name (e.g.
    because the same image was downloaded again later), _1, _2, ... is
    appended to the name, so an original is never overwritten.
    """
    target = directory / filename
    if not target.exists():
        return target

    stem = Path(filename).stem
    suffix = Path(filename).suffix
    counter = 1
    while True:
        target = directory / f"{stem}_{counter}{suffix}"
        if not target.exists():
            return target
        counter += 1


def move_to_done(src_path, folders, stats, log):
    """Moves a processed original to 4_Converted_Done/."""
    try:
        target = unique_target(folders.converted_done, src_path.name)
        shutil.move(str(src_path), str(target))
        stats["moved"] += 1
        if target.name != src_path.name:
            log(f"  moved as {target.name} (name already existed in {folders.converted_done.name})")
    except Exception as e:
        stats["move_failed"].append((src_path.name, str(e)))
        log(f"ERROR moving {src_path.name}: {e}")


def convert_images(folders, keep_originals=False, log=print):
    """Runs one conversion round. Returns the stats dict, or None if there was
    nothing to do."""
    folders.converted.mkdir(exist_ok=True)
    if not keep_originals:
        folders.converted_done.mkdir(exist_ok=True)

    stats = {
        "converted_avif": 0,
        "converted_webp": 0,
        "converted_png": 0,
        "copied_jpg": 0,
        "overwritten": 0,
        "skipped_duplicate": 0,
        "moved": 0,
        "failed": [],
        "move_failed": [],
    }

    all_source_files = [
        p for p in folders.downloads.iterdir()
        if p.is_file() and p.suffix.lower() in IMAGE_EXTS
    ]

    if not all_source_files:
        log(f"No images found in {folders.downloads.name} - nothing to do.")
        return None

    if not AVIF_SUPPORTED and any(p.suffix.lower() == ".avif" for p in all_source_files):
        log("WARNING: no AVIF support on this machine; .avif files will fail.")

    log(f"{len(all_source_files)} source files found in {folders.downloads.name}")

    # Only make the backup here: with an empty source folder there is nothing
    # to process and a zip with 0 files is pointless.
    make_backup(folders, log)

    by_stem = {}
    for p in all_source_files:
        by_stem.setdefault(p.stem, []).append(p)

    groups = []
    for stem, candidates in sorted(by_stem.items()):
        candidates_by_ext = {c.suffix.lower(): c for c in candidates}
        chosen_ext = next(ext for ext in EXTENSION_PRIORITY if ext in candidates_by_ext)
        chosen = candidates_by_ext[chosen_ext]
        duplicates = [c for c in candidates if c != chosen]
        groups.append((chosen, duplicates))

        for dup in duplicates:
            stats["skipped_duplicate"] += 1
            log(f"DUPLICATE skipped: {dup.name} ({chosen.name} takes priority)")

    for src_path, duplicates in groups:
        dst_path = folders.converted / (src_path.stem + ".jpg")
        succeeded = False

        # A new download always wins over an existing .jpg: it gets
        # overwritten. The previous originals remain in 4_Converted_Done/.
        replaces_existing = dst_path.exists()

        ext = src_path.suffix.lower()
        try:
            if ext in COPY_EXTS:
                shutil.copy2(src_path, dst_path)
                stats["copied_jpg"] += 1
            elif ext == ".webp":
                convert_to_white_jpg(src_path, dst_path)
                stats["converted_webp"] += 1
            elif ext == ".png":
                convert_to_white_jpg(src_path, dst_path)
                stats["converted_png"] += 1
            elif ext == ".avif":
                convert_to_white_jpg(src_path, dst_path)
                stats["converted_avif"] += 1

            if replaces_existing:
                stats["overwritten"] += 1
                log(f"REPLACED: {src_path.name} -> {dst_path.name} (new version)")
            else:
                log(f"OK: {src_path.name} -> {dst_path.name}")
            succeeded = True
        except Exception as e:
            stats["failed"].append((src_path.name, str(e)))
            log(f"ERROR with {src_path.name}: {e}")

        # Only move on success: failed files stay in 2_Image_Downloads/ so
        # they do not silently disappear. Duplicates are moved along, because
        # their .jpg has already been created via `chosen`.
        if succeeded and not keep_originals:
            move_to_done(src_path, folders, stats, log)
            for dup in duplicates:
                move_to_done(dup, folders, stats, log)

    total_in_output = len(list(folders.converted.glob("*.jpg")))
    remaining = [
        f for f in folders.downloads.iterdir()
        if f.is_file() and f.suffix.lower() in IMAGE_EXTS
    ]

    log("")
    log("Summary of this run:")
    log(f"  .avif -> .jpg converted : {stats['converted_avif']}")
    log(f"  .webp -> .jpg converted : {stats['converted_webp']}")
    log(f"  .png  -> .jpg converted : {stats['converted_png']}")
    log(f"  .jpg  copied            : {stats['copied_jpg']}")
    log(f"  replaced (new version)  : {stats['overwritten']}")
    log(f"  skipped (duplicate)     : {stats['skipped_duplicate']}")
    log(f"  originals moved         : {stats['moved']}")
    log(f"  failed                  : {len(stats['failed'])}")
    for name, error in stats["failed"]:
        log(f"    - {name}: {error}")
    if stats["move_failed"]:
        log(f"  move failed             : {len(stats['move_failed'])}")
        for name, error in stats["move_failed"]:
            log(f"    - {name}: {error}")
    log(f"  total in {folders.converted.name} : {total_in_output}")
    log(f"  still in {folders.downloads.name}  : {len(remaining)}")

    return stats
