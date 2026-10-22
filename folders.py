"""
Knows the folder layout the tool works in, and nothing else.

Every person has the same structure (see the new-person template in
NextGen Datacleaning/Studenten):

    <First name Last name>/Assets_downloads/Images/
        0_Supplier_Downloads/    supplier files + Rename_list.xlsx
            DONE/                supplier files already renamed (made when needed)
            Lists/               archived lists of earlier rounds (made when needed)
        2_Image_Downloads/       downloaded images go here, with SAP names
        1_Converted_images/      converted .jpg files, current round
        3_ZIP_uploads_STEP/      zip files ready for STEP
            DONE/                zip files already uploaded
        4_Converted_Done/        processed originals (backup)
        5_Uploaded/              archive of everything already zipped
    <First name Last name>/Assets_downloads/PDF/
                                 renamed supplier PDFs (made when needed)
        <type>/<EN|FR|NL>/       the documents of one type and language
            DONE/                documents already zipped, uploaded or transferred
        ZIP/                     zip files of STEP-named PDFs (made when needed)
            DONE/                zip files already uploaded

People will pick either their person folder or the Images folder itself, so
find_images_dir() accepts both instead of making them guess which one.
"""

from pathlib import Path

SUPPLIER = "0_Supplier_Downloads"
SUPPLIER_DONE = "DONE"
LISTS = "Lists"
DOWNLOADS = "2_Image_Downloads"
CONVERTED = "1_Converted_images"
ZIPS = "3_ZIP_uploads_STEP"
ZIPS_DONE = "DONE"
CONVERTED_DONE = "4_Converted_Done"
UPLOADED = "5_Uploaded"
PDFS = "PDF"            # next to the Images folder, not inside it
PDFS_DONE = "DONE"      # in every language folder under PDF
PDF_ZIPS = "ZIP"        # in PDF, next to the type folders
PDF_ZIPS_DONE = "DONE"
VARIANTS_FILE = "variants_pending.json"


class Folders:
    """All paths for one Images folder."""

    def __init__(self, images_dir):
        self.images = Path(images_dir)
        self.supplier = self.images / SUPPLIER
        self.supplier_done = self.supplier / SUPPLIER_DONE
        self.lists = self.supplier / LISTS
        self.downloads = self.images / DOWNLOADS
        self.converted = self.images / CONVERTED
        self.zips = self.images / ZIPS
        self.zips_done = self.zips / ZIPS_DONE
        self.converted_done = self.images / CONVERTED_DONE
        self.uploaded = self.images / UPLOADED
        self.pdfs = self.images.parent / PDFS
        self.pdf_zips = self.pdfs / PDF_ZIPS
        self.pdf_zips_done = self.pdf_zips / PDF_ZIPS_DONE
        # Variants that get their picture after the next conversion.
        self.variants_file = self.supplier / VARIANTS_FILE

    def all(self):
        # supplier_done and pdfs are left out: they are made when first used,
        # so nobody looks at an empty folder wondering what it is for.
        return [self.supplier, self.downloads, self.converted, self.zips, self.zips_done,
                self.converted_done, self.uploaded]

    def missing(self):
        return [p for p in self.all() if not p.is_dir()]

    def create_missing(self):
        for p in self.all():
            p.mkdir(parents=True, exist_ok=True)

    def person_name(self):
        """Name used in the zip file names.

        Inside the standard structure that is the person folder two levels up
        ("Lisa RACAJ" -> "Lisa_RACAJ"). A loose Images folder somewhere else has
        no person folder above it, so its own name is the best we have.
        """
        if self.images.parent.name == "Assets_downloads":
            name = self.images.parents[1].name
        else:
            name = self.images.name
        return name.replace(" ", "_").replace("-", "_")


def find_images_dir(chosen):
    """Returns the Images folder for whatever folder someone picked, or None.

    Accepts the person folder, its Assets_downloads folder, the Images folder
    itself, or one of the numbered folders inside it.
    """
    chosen = Path(chosen)
    candidates = [
        chosen,
        chosen / "Images",
        chosen / "Assets_downloads" / "Images",
        chosen.parent,                       # picked e.g. 2_Image_Downloads
        chosen.parent.parent,                # picked 0_Supplier_Downloads/DONE
    ]
    for candidate in candidates:
        if (candidate / DOWNLOADS).is_dir():
            return candidate
    return None


def count_files(folder, suffixes=None):
    """Number of files in a folder (not recursive), 0 if it does not exist."""
    if not folder.is_dir():
        return 0
    return sum(
        1 for p in folder.iterdir()
        if p.is_file() and (suffixes is None or p.suffix.lower() in suffixes)
    )
