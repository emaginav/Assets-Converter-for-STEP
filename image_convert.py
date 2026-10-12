"""
Converts all .avif, .png, .webp, .tif/.tiff, .gif, .bmp and .heic/.heif files
from 2_Image_Downloads/ to .jpg with a white background (instead of
transparency), at maximum quality and without changing the resolution.
Existing .jpg files are simply copied along. The result goes into
1_Converted_images/.

CMYK images (common in supplier TIFFs) are converted to RGB through their own
colour profile, so the colours stay right. 16-bit images are brought down to
8 bit, which is all a JPEG can hold. Of an animated GIF or a multi-page TIFF
only the first image is used.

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

import io
import shutil
import time
import zipfile
from pathlib import Path

from PIL import Image, ImageCms, ImageOps

try:
    # Registers AVIF support with older Pillow versions (pip install
    # pillow-avif-plugin). Pillow 11.3+ handles AVIF on its own, which is what
    # the built exe uses.
    import pillow_avif  # noqa: F401
except ImportError:
    pass

try:
    # HEIC/HEIF (iPhone photos) is not built into Pillow; it needs
    # pip install pillow-heif, which the built exe includes.
    from pillow_heif import register_heif_opener
    register_heif_opener()
except ImportError:
    pass

AVIF_SUPPORTED = ".avif" in Image.registered_extensions()
HEIC_SUPPORTED = ".heic" in Image.registered_extensions()

JPEG_QUALITY = 100

SUPPORTED_CONVERT_EXTS = {".avif", ".png", ".webp", ".tif", ".tiff", ".gif",
                          ".bmp", ".heic", ".heif"}
COPY_EXTS = {".jpg", ".jpeg"}
IMAGE_EXTS = SUPPORTED_CONVERT_EXTS | COPY_EXTS

# If several source files exist for the same file name (e.g. both
# "13225447.jpg" and "13225447.avif"), this order determines which single
# version is used: an existing .jpg always takes priority (it is copied, not
# recompressed), followed by the lossless formats, then the lossy ones, and
# last the formats that are rarely a good product image (GIF, BMP).
EXTENSION_PRIORITY = [".jpg", ".jpeg", ".png", ".tif", ".tiff", ".webp",
                      ".heic", ".heif", ".avif", ".gif", ".bmp"]

_SRGB_PROFILE = ImageCms.createProfile("sRGB")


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
    if img.mode in ("RGBA", "LA", "PA", "RGBa", "La"):
        return True
    if img.mode in ("P", "L", "RGB") and "transparency" in img.info:
        return True
    return False


def to_8bit(img):
    """16-bit and 32-bit greyscale (mode I;16, I or F, from TIFF or PNG) to
    8-bit greyscale. A plain convert("RGB") clips those values and turns most
    of the image white."""
    if img.mode.startswith("I;16") or img.mode == "I":
        return img.convert("I").point(lambda v: v * (1 / 256)).convert("L")
    if img.mode == "F":
        return img.point(lambda v: v * 255).convert("L")
    return img


def cmyk_to_rgb(img, icc_profile):
    """CMYK to RGB through the image's own profile when it has one. Returns
    the RGB image; the result is sRGB, so the CMYK profile must not be saved
    with it (a CMYK profile on an RGB JPEG gives wrong colours)."""
    if icc_profile:
        try:
            source = ImageCms.ImageCmsProfile(io.BytesIO(icc_profile))
            return ImageCms.profileToProfile(
                img, source, _SRGB_PROFILE, outputMode="RGB",
                renderingIntent=ImageCms.Intent.PERCEPTUAL)
        except Exception:
            pass  # a broken profile: the plain conversion below is close enough
    return img.convert("RGB")


def is_rgb_profile(icc_profile):
    """True if the colour profile describes RGB. A greyscale or CMYK profile
    on an RGB JPEG gives wrong colours, or a file some programs refuse."""
    try:
        profile = ImageCms.ImageCmsProfile(io.BytesIO(icc_profile))
        return profile.profile.xcolor_space.strip() == "RGB"
    except Exception:
        return False


def convert_to_white_jpg(src_path, dst_path):
    with Image.open(src_path) as opened:
        img = ImageOps.exif_transpose(opened)

        icc_profile = img.info.get("icc_profile")
        dpi = img.info.get("dpi")

        img = to_8bit(img)

        if img.mode == "CMYK":
            rgb_img = cmyk_to_rgb(img, icc_profile)
            icc_profile = None
        elif has_transparency(img):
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
        if icc_profile and is_rgb_profile(icc_profile):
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
        "converted": {},        # per source extension, e.g. {".png": 12}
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
    if not HEIC_SUPPORTED and any(p.suffix.lower() in (".heic", ".heif") for p in all_source_files):
        log("WARNING: no HEIC support on this machine; .heic files will fail.")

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
            else:
                convert_to_white_jpg(src_path, dst_path)
                stats["converted"][ext] = stats["converted"].get(ext, 0) + 1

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
    # Only the formats that occurred, in a fixed order; a round of .png and
    # .webp does not need eight lines of zeros.
    for ext in EXTENSION_PRIORITY:
        if ext in stats["converted"]:
            log(f"  {ext:<5} -> .jpg converted : {stats['converted'][ext]}")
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
