"""
Converts all .avif, .png, .webp, .tif/.tiff, .gif, .bmp, .heic/.heif and .psd files
from 2_Image_Downloads/ to .jpg with a white background (instead of
transparency), at maximum quality. An image whose longest side is above
3000 px (the Lyreco Asset Guidelines' maximum) is scaled down to 3000 px,
keeping its proportions; smaller images keep their size. A .jpg that is too
large is therefore re-encoded instead of copied.
Existing .jpg files are simply copied along. The result goes into
1_Converted_images/.

CMYK images (common in supplier TIFFs) are converted to RGB through their own
colour profile, so the colours stay right. 16-bit images are brought down to
8 bit, which is all a JPEG can hold. Of an animated GIF or a multi-page TIFF
only the first image is used.

Ported from convert_to_jpg.py in the new-person template. The rules are the
same; the difference is that paths come in as a Folders object and messages go
to a `log` function, so the app can show them in its window.

No backup zip is made: the originals themselves go to 4_Converted_Done/,
and a zip of every round only filled the synced Teams folder.

Variants (SAP codes of one PG ID) are not placed in 2_Image_Downloads/ by
step 2: a 45 MB PSD copied for 30 variants is 1.3 GB for one picture. Step 2
writes down which variant gets which picture instead (variants_pending.json
in 0_Supplier_Downloads/), and after converting, the finished .jpg is copied
under each variant's name. A variant whose picture is not converted yet
waits for the next round.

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
import json
import shutil
from pathlib import Path

from PIL import Image, ImageCms, ImageOps, PngImagePlugin

from asset_guidelines import MAX_LONGEST_SIDE

# Pillow refuses a PNG with a text chunk over 1 MB (64 MB for all of them) and
# raises "Decompressed data too large". Ansell PNGs made from layered TIFFs
# (ImageMagick) carry the Photoshop layers as text, "Raw profile type
# tiff:37724": 36 MB for a 522x1499 picture. The text is never used (it is
# not saved into the JPEG), so the limits are raised instead of failing. Set
# here, at import, so step 2's format check (supplier_files) gets it too.
PngImagePlugin.MAX_TEXT_CHUNK = 256 * 1024 * 1024
PngImagePlugin.MAX_TEXT_MEMORY = 256 * 1024 * 1024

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

# .psd: Pillow reads the merged image Photoshop stores next to the layers
# (8 bit per channel; a 16-bit PSD fails and stays in 2_Image_Downloads).
SUPPORTED_CONVERT_EXTS = {".avif", ".png", ".webp", ".tif", ".tiff", ".gif",
                          ".bmp", ".heic", ".heif", ".psd"}
COPY_EXTS = {".jpg", ".jpeg"}
IMAGE_EXTS = SUPPORTED_CONVERT_EXTS | COPY_EXTS

# If several source files exist for the same file name (e.g. both
# "13225447.jpg" and "13225447.avif"), this order determines which single
# version is used: an existing .jpg always takes priority (it is copied, not
# recompressed), followed by the lossless formats, then the lossy ones, and
# last the formats that are rarely a good product image (GIF, BMP).
EXTENSION_PRIORITY = [".jpg", ".jpeg", ".png", ".tif", ".tiff", ".psd", ".webp",
                      ".heic", ".heif", ".avif", ".gif", ".bmp"]

_SRGB_PROFILE = ImageCms.createProfile("sRGB")


def load_variants(folders):
    """{variant stem: stem of the picture it gets} still waiting to be copied."""
    try:
        return json.loads(folders.variants_file.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_variants(folders, variants):
    if variants:
        folders.variants_file.parent.mkdir(parents=True, exist_ok=True)
        folders.variants_file.write_text(json.dumps(variants, indent=1, sort_keys=True),
                                         encoding="utf-8")
    else:
        folders.variants_file.unlink(missing_ok=True)


def add_variants(folders, variants):
    """Step 2: these variants get these pictures after the next conversion.
    A later round's choice for the same variant replaces an earlier one."""
    if variants:
        save_variants(folders, {**load_variants(folders), **variants})


def copy_variants(folders, log):
    """Copies each converted picture to the variants waiting for it, as
    <variant>.jpg in 1_Converted_images. A new copy replaces an older one, as
    a new download does. Returns (copied, still waiting)."""
    variants = load_variants(folders)
    copied = 0
    for variant, donor in sorted(variants.items()):
        src = folders.converted / (donor + ".jpg")
        if not src.exists():
            continue
        try:
            shutil.copy2(src, folders.converted / (variant + ".jpg"))
        except Exception as e:
            log(f"ERROR copying {src.name} to variant {variant}.jpg: {e}")
            continue
        del variants[variant]
        copied += 1
    save_variants(folders, variants)
    if copied:
        log(f"Variants: {copied} picture(s) copied to their variants' SAP codes")
    if variants:
        log(f"NOTE: {len(variants)} variant(s) wait for a picture that is not converted yet: "
            + ", ".join(sorted(set(variants.values()))[:10]))
    return copied, len(variants)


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

        # After flattening, so the white background is resampled along with
        # the product instead of the transparent edge turning grey.
        resized = max(rgb_img.size) > MAX_LONGEST_SIDE
        if resized:
            rgb_img = ImageOps.contain(rgb_img, (MAX_LONGEST_SIDE, MAX_LONGEST_SIDE),
                                       Image.Resampling.LANCZOS)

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
        return rgb_img.size if resized else None


def too_large(path):
    """True when the longest side is above the maximum; reads only the header.
    The EXIF rotation does not matter: it swaps width and height, not the
    longest side."""
    try:
        with Image.open(path) as img:
            return max(img.size) > MAX_LONGEST_SIDE
    except Exception:
        return False   # the copy below reports what is wrong with it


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
        "variants": 0,
        "resized": 0,           # scaled down to MAX_LONGEST_SIDE
    }

    all_source_files = [
        p for p in folders.downloads.iterdir()
        if p.is_file() and p.suffix.lower() in IMAGE_EXTS
    ]

    # Variants can still be waiting for a picture converted in an earlier
    # round, so an empty 2_Image_Downloads is not always nothing to do.
    if not all_source_files and not load_variants(folders):
        log(f"No images found in {folders.downloads.name} - nothing to do.")
        return None

    if not AVIF_SUPPORTED and any(p.suffix.lower() == ".avif" for p in all_source_files):
        log("WARNING: no AVIF support on this machine; .avif files will fail.")
    if not HEIC_SUPPORTED and any(p.suffix.lower() in (".heic", ".heif") for p in all_source_files):
        log("WARNING: no HEIC support on this machine; .heic files will fail.")

    log(f"{len(all_source_files)} source files found in {folders.downloads.name}")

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
            new_size = None
            if ext in COPY_EXTS and not too_large(src_path):
                shutil.copy2(src_path, dst_path)
                stats["copied_jpg"] += 1
            else:
                new_size = convert_to_white_jpg(src_path, dst_path)
                stats["converted"][ext] = stats["converted"].get(ext, 0) + 1
            if new_size:
                stats["resized"] += 1
            note = f"  (scaled down to {new_size[0]}x{new_size[1]} px)" if new_size else ""

            if replaces_existing:
                stats["overwritten"] += 1
                log(f"REPLACED: {src_path.name} -> {dst_path.name} (new version){note}")
            else:
                log(f"OK: {src_path.name} -> {dst_path.name}{note}")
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

    stats["variants"], _ = copy_variants(folders, log)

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
    if stats["resized"]:
        log(f"  scaled down to {MAX_LONGEST_SIDE} px : {stats['resized']}")
    log(f"  replaced (new version)  : {stats['overwritten']}")
    log(f"  skipped (duplicate)     : {stats['skipped_duplicate']}")
    if stats["variants"]:
        log(f"  copied to variants      : {stats['variants']}")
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
