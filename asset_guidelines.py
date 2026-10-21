"""
Checks the converted .jpg files against the Lyreco Asset Guidelines and
reports what does not comply. It only reports: nothing is changed.

The rules, from "PDX Training - How to submit images via PDX" (page 6) and
"2026 LYRECO CR Selection - Assets Guide" (page 4):

  - JPG only                     -> the file must really be a JPEG; a .png
                                    renamed to .jpg is copied along as-is
  - 1500 to 3000 px on the longest side
  - at least 300 dpi             -> only a dpi that is in the file is judged
  - the product takes at least 90% of the picture (no blank space around it)
  - naming: SAPCODE.jpg, SAPCODE_d1.jpg, ... no space, dot or comma

How "90% of the picture" is measured: on a white background, the product is
everything darker than near-white, and its bounding box must span at least
90% of the image's width or of its height. A pen lying horizontally fills
the width but never the height, so requiring both would fail every pen.
On a background that is not white (a photo on a desk, a grey studio) the
product cannot be told apart from it; those images are listed as "check by
eye" instead of being guessed at.

dpi is only a number stored in the file; the pixels are the same whether it
says 72 or 300, and the real quality rule is the pixel size above. So the
tool never writes 300 into a file to make the check pass. A dpi that is in
the file and is below 300 is reported (more, such as 350, is fine); a file without one (webp, avif and most
downloads) shows "unknown" and is not counted as a problem. Pillow writes 1
dpi into a TIFF that had no resolution, so 1 also counts as unknown.

The Assets Guide also asks for CMYK. That rule is not applied, by decision:
converting to JPG means RGB (the webshop shows RGB, the PDX training does
not ask for CMYK, and the same guide asks RGB for spinsets). The colour mode
is shown in the report for information, not counted as a problem.
"""

import re
from dataclasses import dataclass, field

from PIL import Image

MIN_LONGEST_SIDE = 1500
MAX_LONGEST_SIDE = 3000
MIN_DPI = 300
MIN_PRODUCT_FILL = 0.90

NAME_PATTERN = re.compile(r"^\d+(_d\d+)?$")

# Grey values (0-255): a pixel lighter than this is background. JPEG noise
# and soft shadows on a white studio background stay above it.
WHITE_LEVEL = 235
# Fill is measured on a reduced copy; plenty for a percentage, and it keeps a
# round of 2,000 images fast.
MEASURE_SIZE = 600

# Problem kinds, in the order the report lists them.
KINDS = {
    "format": "not a real JPEG",
    "small": f"smaller than {MIN_LONGEST_SIDE} px",
    "large": f"larger than {MAX_LONGEST_SIDE} px",
    "fill": f"product fills less than {MIN_PRODUCT_FILL:.0%}",
    "name": "name not SAPCODE.jpg / SAPCODE_dN.jpg",
    "dpi": f"with a dpi below {MIN_DPI}",
    "eye": "check by eye (background not white)",
}


@dataclass
class Check:
    name: str
    width: int = 0
    height: int = 0
    dpi: str = ""                   # "" when the file has no (real) dpi
    lowest_dpi: int = 0             # the lower of x and y, 0 when unknown
    mode: str = ""
    fill: float | None = None       # None when it could not be measured
    problems: dict = field(default_factory=dict)   # kind -> message

    @property
    def longest(self):
        return max(self.width, self.height)


def _dpi(info):
    """(text for the report, lowest of x and y), or ("", 0) when unknown."""
    dpi = info.get("dpi")
    if not dpi:
        return "", 0
    x, y = (round(float(v)) for v in dpi)
    if x <= 1 and y <= 1:
        return "", 0    # a placeholder, not a resolution anyone set
    return (str(x) if x == y else f"{x}x{y}"), min(x, y)


def _corners_white(grey):
    """True when at least three of the four corners are background. A product
    may touch one corner; a coloured or photographed background fills all."""
    w, h = grey.size
    # Small: a well-cropped product with a margin of 1-2% must not reach
    # into the corner patches, or every good image would be "check by eye".
    size = max(2, min(w, h) // 100)
    boxes = [(0, 0, size, size), (w - size, 0, w, size),
             (0, h - size, size, h), (w - size, h - size, w, h)]
    white = 0
    for box in boxes:
        patch = grey.crop(box)
        light = sum(patch.histogram()[WHITE_LEVEL:])
        if light >= 0.9 * patch.width * patch.height:
            white += 1
    return white >= 3


def measure_fill(img):
    """Share of the image the product spans (0-1), or None when the
    background is not white and the product cannot be told apart."""
    grey = img.convert("L")
    grey.thumbnail((MEASURE_SIZE, MEASURE_SIZE))
    if not _corners_white(grey):
        return None
    product = grey.point(lambda v: 255 if v < WHITE_LEVEL else 0)
    box = product.getbbox()
    if box is None:
        return 0.0
    left, top, right, bottom = box
    return max((right - left) / grey.width, (bottom - top) / grey.height)


def check_image(path):
    check = Check(name=path.name)

    if not NAME_PATTERN.match(path.stem):
        check.problems["name"] = "name not SAPCODE.jpg / SAPCODE_dN.jpg"

    try:
        with Image.open(path) as img:
            if img.format != "JPEG":
                check.problems["format"] = f"is a {img.format} file named .jpg"
            check.width, check.height = img.size
            check.dpi, check.lowest_dpi = _dpi(img.info)
            check.mode = img.mode
            if img.format == "JPEG":
                # Decode at reduced size: far faster, and fill is a percentage.
                img.draft("RGB", (MEASURE_SIZE, MEASURE_SIZE))
            check.fill = measure_fill(img)
    except Exception as e:
        check.problems["format"] = f"cannot be read: {e}"
        return check

    if check.longest < MIN_LONGEST_SIDE:
        check.problems["small"] = f"{check.longest} px (min {MIN_LONGEST_SIDE})"
    elif check.longest > MAX_LONGEST_SIDE:
        check.problems["large"] = f"{check.longest} px (max {MAX_LONGEST_SIDE})"

    if check.dpi and check.lowest_dpi < MIN_DPI:
        check.problems["dpi"] = f"{check.dpi} dpi (min {MIN_DPI})"

    if check.fill is None:
        check.problems["eye"] = "background not white: product size not measured"
    elif check.fill < MIN_PRODUCT_FILL:
        check.problems["fill"] = f"product fills {check.fill:.0%} (min {MIN_PRODUCT_FILL:.0%})"

    return check


def check_folder(directory):
    """Checks every .jpg in `directory`, sorted by name."""
    return [check_image(p) for p in sorted(directory.glob("*.jpg"))]


def count_by_kind(checks):
    return {kind: sum(1 for c in checks if kind in c.problems) for kind in KINDS}


def log_summary(checks, log, max_lines=15):
    """Writes the outcome to the message window: one line per kind, then the
    files with a problem."""
    if not checks:
        return
    counts = count_by_kind(checks)
    flagged = [c for c in checks if c.problems]
    log("")
    log("Asset guidelines check (Lyreco Asset Guidelines):")
    if not flagged:
        log(f"  Done: all {len(checks)} images comply.")
        return
    for kind, label in KINDS.items():
        if counts[kind]:
            log(f"  WARNING: {counts[kind]} image(s) {label}")

    for c in flagged[:max_lines]:
        log(f"    - {c.name}: {'; '.join(c.problems.values())}")
    if len(flagged) > max_lines:
        log(f"    ... and {len(flagged) - max_lines} more, see the 'Guidelines' sheet in the report")
