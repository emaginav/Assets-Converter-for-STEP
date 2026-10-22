"""
Builds the stakeholder presentation of Assets Converter for STEP: a landscape
deck of thirteen slides, one file per language (EN and NL), next to this script.

    python make_presentation_pptx.py

The Excel examples use the same codes and file names as the user manual
(manual/make_manual.py); the Result texts are the tool's own, which is why
they stay in English in both decks. manual/app.png is the window screenshot.
Colours follow lyreco_theme.py; the font is Jost (PowerPoint substitutes
another font on a PC without it).
"""
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

HERE = Path(__file__).resolve().parent
SHOT = HERE.parent / "app.png"
# Screenshots of a demo round, made by manual/make_screenshots.py.
SHOTS = HERE.parent / "shots"
# The Lyreco logo, rendered to PNG from the design system's
# logo/Lyreco_logo_positive.svg and Lyreco_logo_negative.svg.
LOGO_ON_WHITE = HERE / "lyreco_logo_positive.png"
LOGO_ON_BLUE = HERE / "lyreco_logo_negative.png"
sys.path.insert(0, str(HERE.parents[1]))
from version import APP_VERSION as V  # noqa: E402

BLUE = RGBColor(0x2D, 0x2E, 0x87)
NAVY = RGBColor(0x1E, 0x1F, 0x5E)
GREEN = RGBColor(0x9A, 0xC3, 0x1C)
SOFT = RGBColor(0xEA, 0xEA, 0xF3)
PALE = RGBColor(0xF4, 0xF5, 0xFA)
LINE = RGBColor(0xE0, 0xE8, 0xF0)
INK = RGBColor(0x2A, 0x3A, 0x4E)
MUTED = RGBColor(0x4A, 0x62, 0x80)
OK = RGBColor(0x2E, 0x7D, 0x32)
RED = RGBColor(0xC0, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ON_NAVY = RGBColor(0xC8, 0xC9, 0xE6)
# Excel's own look, for the example sheets (as in the manual).
XL_HEAD = RGBColor(0xD9, 0xD9, 0xD9)
XL_INDEX = RGBColor(0xF3, 0xF3, 0xF3)
XL_GRID = "C8C8C8"
XL_OK = RGBColor(0xE2, 0xEF, 0xDA)
XL_FAIL = RGBColor(0xF8, 0xCB, 0xAD)

FONT = "Jost"
MONO = "Consolas"
W, H, M = 13.333, 7.5, 0.6

FRISTADS = "…/115699-545_f545_"

# ───────────────────────────────────────────────────────────────── text

TEXT = {
    "EN": {
        "eyebrow": f"LYRECO BENELUX · PRODUCT CONTENT · VERSION {V}",
        "lead": "From supplier file to STEP upload with a few clicks. One Windows program downloads and "
                "renames supplier images and documents, converts them to the Lyreco standard, checks them "
                "against the Asset Guidelines and packs them for upload.",
        "facts": [("1", "program with buttons"), ("5", "steps per round"), ("0", "Python, terminal or macros")],
        "page": "Assets Converter for STEP · version " + V,

        "steps_kicker": "HOW IT WORKS",
        "steps_title": "One round in five steps",
        "steps": [
            ("Choose your folder", "Pick your own person folder once. The tool remembers it and shows how "
             "many images wait at each stage.", "Assets_downloads\\Images"),
            ("Download & rename", "Fill in Rename_list.xlsx: per row a SAP code, an Image number and a link "
             "or the supplier's file name. Documents go on the PDF sheet. Archive list empties it after the round.",
             "2_Image_Downloads\nPDF\\<type>\\<language>"),
            ("Convert images", "Everything becomes a .jpg with a white background, checked against the Asset "
             "Guidelines. An Excel report shows what is missing.", "1_Converted_images\n+ Excel report"),
            ("Make zip files", "The images are bundled into zips of at most 400, ready to upload to STEP, "
             "and archived. PDFs get zips of their own.", "3_ZIP_uploads_STEP\nPDF\\ZIP"),
            ("After uploading", "Tick the zips you uploaded, images and PDFs, and move them to DONE. Only "
             "zips that still need uploading remain.", "…\\DONE"),
        ],
        "result": "RESULT",
        "sheet": "sheet",
        "steps_note": "A step turns green when it is done, and orange with a count such as 84/87 when only "
                      "part of it succeeded.",

        "img_kicker": "STEP 2 · THE EXCEL LIST",
        "img_title": "One row per image, the tool does the naming",
        "img_sub": "Paste SAP Code and PG ID, add the Image number and a link or the supplier's file name. "
                   "The Result column says per row what happened.",
        "img_rules": [("Image number", "0 or empty = main image, 1 = _d1, 2 = _d2 …"),
                      ("Real extension", "a PNG stays .png, so it is converted properly"),
                      ("Webshop links", "the full-size original instead of a resized copy"),
                      ("Nothing overwritten", "a SAP name that is already there is skipped")],
        "img_out_h": "After conversion",
        "img_out_note": "20570128 is a variant: it gets the images of its PG ID under its own SAP code.",

        "pdf_kicker": "STEP 2 · DOCUMENTS",
        "pdf_title": "Supplier documents get their STEP name and folder",
        "pdf_sub": "The PDF sheet of the same list: Type and Language from a dropdown, the upload date and a "
                   "link. One block per language, with the variants below the row with the link.",
        "pdf_tree_h": "Where they land",
        "pdf_types_h": "Document types",
        "pdf_langs": "Languages: ENBX, FRBX, NLBX",

        "fam_kicker": "PRODUCT FAMILIES",
        "fam_title": "A PG ID with many SAP codes: fill in once",
        "fam_sub": "Example: one PG ID with 30 sizes and 3 images each.",
        "fam_stats": [("Rows in the list", "90", "32"), ("Downloads", "90", "3"),
                      ("Conversions", "90", "3"), ("Files named by hand", "90", "0")],
        "by_hand": "by hand",
        "fam_how_h": "How it works",
        "fam_how": ["Fill in the images for one SAP code of the PG ID.",
                    "Put the other SAP codes below it, with the same PG ID and Source empty.",
                    "Each variant gets the same images under its own name: 20570139_d1 becomes 20570128_d1."],
        "fam_more_h": "Also for documents",
        "fam_more": ["One block per language gives each variant one NL, one FR and one EN document.",
                     "Downloaded and converted once, copied afterwards: 30 variants of a 45 MB Photoshop "
                     "file used to take 1.3 GB.",
                     "The Result column shows where every copy comes from."],

        "q_kicker": "STEP 3 · QUALITY",
        "q_title": "Every image checked against the Asset Guidelines",
        "q_sub": "Notes for information only: nothing is held back or changed. The report's Warnings sheet "
                 "lists them.",
        "checks": [("Size", "1500 to 3000 px on the longest side"),
                   ("Resolution", "at least 300 dpi, when the file has one"),
                   ("Product fill", "the product fills at least 90% of the picture"),
                   ("Format", "a real JPEG, not a renamed PNG"),
                   ("Naming", "123456.jpg or 123456_d1.jpg"),
                   ("Completeness", "missing images per SAP code")],
        "q_table_h": "Report · sheet Warnings (example)",

        "fmt_kicker": "STEP 3 · CONVERTING THE IMAGE FORMAT",
        "fmt_title": "Every common format in, one standard out",
        "fmt_out": ".jpg\nRGB · white background",
        "fmt_note": "Transparent backgrounds become white. Photoshop files are read from their merged image.",
        "safe_h": "Safe by design",
        "safe": [("Your folder only", "The tool only works inside the folder you chose. It never touches "
                  "anyone else's files."),
                 ("Nothing twice", "A name that already exists, or was already converted or uploaded, is "
                  "skipped, for images and documents alike."),
                 ("Always a backup", "Originals are kept in 4_Converted_Done until you clear them with "
                  "Clean up. A file that cannot be converted stays where it was, with the reason.")],

        "mode_kicker": "STEP 2 · DOCUMENTS",
        "mode_title": "STEP upload or RPA transfer: you choose",
        "mode_sub": "Below the PDF buttons you choose what the names are for. The tool remembers your choice.",
        "modes": [
            ("STEP upload", "SDS_NLBX_14731396_2026-10-21.pdf",
             ["Make PDF zips bundles every STEP-named PDF into zips of at most 400, in PDF\\ZIP.",
              "Each zipped PDF moves to the DONE folder next to it.",
              "After uploading, tick the zips in step 5: they move to PDF\\ZIP\\DONE."]),
            ("RPA transfer", "14731396.pdf",
             ["The SAP code only, in the same type and language folder.",
              "Drag the files to the SharePoint folder of the robot. They are never zipped.",
              "PDFs that already have a STEP name are renamed to their SAP code too."]),
        ],
        "mode_note": "Either way, every language folder gets a DONE folder for what is uploaded or transferred.",

        "tidy_kicker": "AFTER THE ROUND",
        "tidy_title": "A clean list and folders that do not keep growing",
        "tidy": [
            ("Archive list", "A copy of the list with its Result column goes to 0_Supplier_Downloads\\Lists. "
             "The list is empty again, with its dropdowns, for the next round."),
            ("Nothing twice", "Forgot to empty the list? Images already converted or uploaded and PDFs already "
             "in DONE are skipped, not downloaded again."),
            ("Clean up", "Empty 4_Converted_Done, 5_Uploaded and the DONE folders when you decide. One "
             "button for images, one for PDFs; the tool asks first."),
        ],
        "tidy_note": "Clean up deletes for good, not to the Recycle Bin. In Teams, SharePoint's recycle bin "
                     "keeps the files for a while.",
        "tidy_shots": ["Clean up: two folders ticked, with their size", "The question before anything is deleted"],

        "xl_kicker": "STEP 2 · IN EXCEL",
        "xl_title": "The list after a round, as you see it in Excel",
        "xl_shots": ["Images sheet after Download & rename: green is done, red says why not",
                     "PDF sheet after Download PDFs: DOC name shows the name, Result the folder"],

        "tool_kicker": "STEP 2 AND 5 · IN THE TOOL",
        "tool_title": "Buttons, choices and folders",
        "tool_shots": ["Step 2: the PDF buttons and the choice STEP upload or RPA transfer",
                       "Step 5: tick what you uploaded, images and PDFs",
                       "PDF\\Technical Sheet\\NL: documents with their STEP name, and DONE",
                       "PDF\\ZIP after Make PDF zips, and DONE for uploaded zips"],

        "conv_kicker": "STEP 3 · AFTER CONVERTING",
        "conv_title": "Notes for information, not a stop sign",
        "conv_shots": ["The messages: per image what the guidelines note",
                       "Only notes: an information message, not a warning",
                       "The report, Warnings sheet: the notes per image"],

        "end_title": "Get started",
        "end": [("One .exe file", "No installation and no Python. Copy it anywhere: a desktop, Teams or "
                 "OneDrive."),
                ("Manual and quick guide", "In Dutch and English, next to the exe in ___TOOLS\\Assets "
                 "Converter for STEP."),
                ("Your own folder", "Each person picks their folder once; the tool remembers it per user.")],
    },
    "NL": {
        "eyebrow": f"LYRECO BENELUX · PRODUCT CONTENT · VERSIE {V}",
        "lead": "Van leveranciersbestand tot upload in STEP met een paar klikken. Eén Windows-programma "
                "downloadt en hernoemt beelden en documenten van leveranciers, zet ze om naar de "
                "Lyreco-standaard, toetst ze aan de Asset Guidelines en verpakt ze voor de upload.",
        "facts": [("1", "programma met knoppen"), ("5", "stappen per ronde"), ("0", "Python, terminal of macro's")],
        "page": "Assets Converter for STEP · versie " + V,

        "steps_kicker": "ZO WERKT HET",
        "steps_title": "Eén ronde in vijf stappen",
        "steps": [
            ("Kies je map", "Kies één keer je eigen persoonsmap. De tool onthoudt ze en toont hoeveel "
             "beelden er per stap wachten.", "Assets_downloads\\Images"),
            ("Downloaden & hernoemen", "Vul Rename_list.xlsx in: per rij een SAP-code, een Image number en "
             "een link of leveranciersbestandsnaam. Documenten op het tabblad PDF. Archive list maakt hem leeg.",
             "2_Image_Downloads\nPDF\\<type>\\<taal>"),
            ("Beelden omzetten", "Alles wordt een .jpg met witte achtergrond, getoetst aan de Asset "
             "Guidelines. Een Excel-rapport toont wat ontbreekt.", "1_Converted_images\n+ Excel-rapport"),
            ("Zip-bestanden maken", "De beelden worden gebundeld in zips van maximaal 400, klaar om op te "
             "laden in STEP, en gearchiveerd. PDF's krijgen eigen zips.", "3_ZIP_uploads_STEP\nPDF\\ZIP"),
            ("Na het opladen", "Vink de opgeladen zips aan, beelden en PDF's, en verplaats ze naar DONE. "
             "Alleen wat nog moet, blijft staan.", "…\\DONE"),
        ],
        "result": "RESULTAAT",
        "sheet": "tabblad",
        "steps_note": "Een stap wordt groen als hij klaar is, en oranje met een telling zoals 84/87 als maar "
                      "een deel gelukt is.",

        "img_kicker": "STAP 2 · DE EXCEL-LIJST",
        "img_title": "Eén rij per beeld, de tool zorgt voor de naam",
        "img_sub": "Plak SAP Code en PG ID, vul het Image number in en een link of een "
                   "leveranciersbestandsnaam. De kolom Result zegt per rij wat er gebeurd is.",
        "img_rules": [("Image number", "0 of leeg = hoofdbeeld, 1 = _d1, 2 = _d2 …"),
                      ("Echte extensie", "een PNG blijft .png en wordt dus correct omgezet"),
                      ("Webshoplinks", "het origineel op volle grootte, geen verkleinde kopie"),
                      ("Niets overschreven", "een SAP-naam die er al is, wordt overgeslagen")],
        "img_out_h": "Na het omzetten",
        "img_out_note": "20570128 is een variant: hij krijgt de beelden van zijn PG ID onder zijn eigen SAP-code.",

        "pdf_kicker": "STAP 2 · DOCUMENTEN",
        "pdf_title": "Leveranciersdocumenten krijgen hun STEP-naam en map",
        "pdf_sub": "Het tabblad PDF van dezelfde lijst: Type en Language uit een keuzelijst, de uploaddatum "
                   "en een link. Eén blok per taal, met de varianten onder de rij met de link.",
        "pdf_tree_h": "Waar ze terechtkomen",
        "pdf_types_h": "Documenttypes",
        "pdf_langs": "Talen: ENBX, FRBX, NLBX",

        "fam_kicker": "PRODUCTFAMILIES",
        "fam_title": "Een PG ID met veel SAP-codes: één keer invullen",
        "fam_sub": "Voorbeeld: één PG ID met 30 maten en telkens 3 beelden.",
        "fam_stats": [("Rijen in de lijst", "90", "32"), ("Downloads", "90", "3"),
                      ("Omzettingen", "90", "3"), ("Manueel hernoemd", "90", "0")],
        "by_hand": "manueel",
        "fam_how_h": "Zo werkt het",
        "fam_how": ["Vul de beelden in voor één SAP-code van de PG ID.",
                    "Zet de andere SAP-codes eronder, met dezelfde PG ID en Source leeg.",
                    "Elke variant krijgt dezelfde beelden onder zijn eigen naam: 20570139_d1 wordt 20570128_d1."],
        "fam_more_h": "Ook voor documenten",
        "fam_more": ["Eén blok per taal geeft elke variant één NL-, één FR- en één EN-document.",
                     "Eén keer gedownload en omgezet, daarna gekopieerd: 30 varianten van een "
                     "Photoshop-bestand van 45 MB namen vroeger 1,3 GB in.",
                     "De kolom Result toont waar elke kopie vandaan komt."],

        "q_kicker": "STAP 3 · KWALITEIT",
        "q_title": "Elk beeld getoetst aan de Asset Guidelines",
        "q_sub": "Enkel meldingen ter info: niets wordt tegengehouden of gewijzigd. Het tabblad Warnings van "
                 "het rapport somt ze op.",
        "checks": [("Grootte", "1500 tot 3000 px aan de langste zijde"),
                   ("Resolutie", "minstens 300 dpi, als het bestand er een heeft"),
                   ("Productvulling", "het product vult minstens 90% van het beeld"),
                   ("Formaat", "een echte JPEG, geen hernoemde PNG"),
                   ("Naam", "123456.jpg of 123456_d1.jpg"),
                   ("Volledigheid", "ontbrekende beelden per SAP-code")],
        "q_table_h": "Rapport · tabblad Warnings (voorbeeld)",

        "fmt_kicker": "STAP 3 · AFBEELDINGSFORMAAT OMZETTEN",
        "fmt_title": "Elk gangbaar formaat in, één standaard uit",
        "fmt_out": ".jpg\nRGB · witte achtergrond",
        "fmt_note": "Transparante achtergronden worden wit. Photoshop-bestanden worden gelezen via hun "
                    "samengevoegde beeld.",
        "safe_h": "Veilig van opzet",
        "safe": [("Alleen jouw map", "De tool werkt alleen in de map die je koos. Bestanden van anderen "
                  "raakt hij nooit."),
                 ("Niets dubbel", "Een naam die al bestaat, of al omgezet of opgeladen is, wordt "
                  "overgeslagen, voor beelden en documenten."),
                 ("Altijd een back-up", "Originelen blijven in 4_Converted_Done tot jij ze opruimt met Clean "
                  "up. Een bestand dat niet omgezet kan worden, blijft staan, met de reden.")],

        "mode_kicker": "STAP 2 · DOCUMENTEN",
        "mode_title": "STEP upload of RPA transfer: jij kiest",
        "mode_sub": "Onder de PDF-knoppen kies je waarvoor de namen dienen. De tool onthoudt je keuze.",
        "modes": [
            ("STEP upload", "SDS_NLBX_14731396_2026-10-21.pdf",
             ["Make PDF zips bundelt elke PDF met STEP-naam in zips van maximaal 400, in PDF\\ZIP.",
              "Elke gezipte PDF gaat naar de DONE-map ernaast.",
              "Na het opladen vink je de zips aan in stap 5: ze gaan naar PDF\\ZIP\\DONE."]),
            ("RPA transfer", "14731396.pdf",
             ["Alleen de SAP-code, in dezelfde map van type en taal.",
              "Sleep de bestanden naar de SharePoint-map van de robot. Ze worden nooit gezipt.",
              "PDF's die al een STEP-naam hebben, krijgen ook hun SAP-code als naam."]),
        ],
        "mode_note": "Hoe je ook kiest: elke taalmap krijgt een DONE-map voor wat opgeladen of verplaatst is.",

        "tidy_kicker": "NA DE RONDE",
        "tidy_title": "Een lege lijst en mappen die niet blijven groeien",
        "tidy": [
            ("Archive list", "Een kopie van de lijst met de kolom Result gaat naar 0_Supplier_Downloads\\Lists. "
             "De lijst is weer leeg, met zijn keuzelijsten, voor de volgende ronde."),
            ("Niets dubbel", "Lijst vergeten leeg te maken? Beelden die al omgezet of opgeladen zijn en PDF's "
             "die al in DONE staan, worden overgeslagen, niet opnieuw gedownload."),
            ("Clean up", "Maak 4_Converted_Done, 5_Uploaded en de DONE-mappen leeg wanneer jij beslist. Eén "
             "knop voor beelden, één voor PDF's; de tool vraagt het eerst."),
        ],
        "tidy_note": "Clean up verwijdert definitief, niet naar de prullenbak. In Teams houdt de prullenbak van "
                     "SharePoint de bestanden nog een tijd bij.",
        "tidy_shots": ["Clean up: twee mappen aangevinkt, met hun grootte", "De vraag voor er iets verwijderd wordt"],

        "xl_kicker": "STAP 2 · IN EXCEL",
        "xl_title": "De lijst na een ronde, zoals je hem in Excel ziet",
        "xl_shots": ["Tabblad Images na Download & rename: groen is gelukt, rood zegt waarom niet",
                     "Tabblad PDF na Download PDFs: DOC name toont de naam, Result de map"],

        "tool_kicker": "STAP 2 EN 5 · IN DE TOOL",
        "tool_title": "Knoppen, keuzes en mappen",
        "tool_shots": ["Stap 2: de PDF-knoppen en de keuze STEP upload of RPA transfer",
                       "Stap 5: vink aan wat je opgeladen hebt, beelden en PDF's",
                       "PDF\\Technical Sheet\\NL: documenten met hun STEP-naam, en DONE",
                       "PDF\\ZIP na Make PDF zips, en DONE voor opgeladen zips"],

        "conv_kicker": "STAP 3 · NA HET OMZETTEN",
        "conv_title": "Meldingen ter info, geen stopbord",
        "conv_shots": ["De meldingen: per beeld wat de guidelines opmerken",
                       "Alleen meldingen: een infovenster, geen waarschuwing",
                       "Het rapport, tabblad Warnings: de meldingen per beeld"],

        "end_title": "Aan de slag",
        "end": [("Eén .exe-bestand", "Geen installatie en geen Python. Zet het waar je wilt: bureaublad, "
                 "Teams of OneDrive."),
                ("Handleiding en snelstart", "In het Nederlands en Engels, naast de exe in ___TOOLS\\Assets "
                 "Converter for STEP."),
                ("Je eigen map", "Iedereen kiest één keer zijn map; de tool onthoudt ze per gebruiker.")],
    },
}

# Example sheets: the tool's own headers and Result texts, as in the manual.
IMAGES_SHEET = [
    ["SAP Code", "PG ID", "Image number", "Source", "Result"],
    ["20570139", "PG_23029680", "0", FRISTADS + "front_01.psd", "OK"],
    ["20570139", "PG_23029680", "1", FRISTADS + "back_01.psd", "OK"],
    ["20570128", "PG_23029680", "", "", "OK (from 20570139, PG_23029680; copied after conversion)"],
    ["14731396", "", "0", "24-185_d0.jpg", "OK"],
    ["13169385", "", "1", "https://zollwebstore.com/…/cache/…/8900-0807-01_full.jpg", "OK (original instead of cache)"],
    ["7304303", "", "0", "https://www.edge-safety.eu/…/V20-WINX.jpg", "Failed: not an image"],
]
IMAGES_OUT = ["20570139.jpg", "20570139_d1.jpg", "20570128.jpg", "20570128_d1.jpg", "14731396.jpg",
              "13169385_d1.jpg"]

PDF_SHEET = [["SAP Code", "PG ID", "Type", "Language", "Year", "Month", "Day", "URL", "DOC name", "Result"]]
for _lang in ("NLBX", "FRBX"):
    PDF_SHEET.append(["20570139", "PG_23029680", "TS", _lang, "2026", "10", "21", "https://…=" + _lang[:2].lower(),
                      f"TS_{_lang}_20570139_2026-10-21.pdf", f"OK (PDF\\Technical Sheet\\{_lang[:2]})"])
    for _sap in ("20570128", "20570117"):
        PDF_SHEET.append([_sap, "PG_23029680", "", "", "", "", "", "", "",
                          f"OK (…\\{_lang[:2]}; from 20570139, PG_23029680)"])

PDF_TYPES = [("DOC", "Declaration Of Conformity"), ("EPD", "Environmental Product Declaration"),
             ("FC", "Food Contact"), ("FNIS", "Food Nutritional Info Sheet"),
             ("GWP", "Global Warming Potential"), ("GTC", "Green Tree Certificate"),
             ("IFU", "Instruction for Use"), ("PEF", "Product Environmental Footprint"),
             ("SVHC", "REACH Declaration for SVHC"), ("SDS", "Safety Data Sheet"),
             ("SC", "Size Charts"), ("TS", "Technical Sheet")]

WARNINGS_SHEET = [
    ["SAP code", "File name", "Size", "Product fill", "DPI", "Check by eye", "Missing images"],
    ["13169385", "13169385_d1.jpg", "", "", "", "background not white: product size not measured", ""],
    ["14731396", "14731396.jpg", "1200 px (min 1500)", "", "72 dpi (min 300)", "", ""],
    ["17974475", "", "", "", "", "", "no main image; missing: _d1"],
    ["20570139", "20570139_d2.jpg", "", "product fills 78% (min 90%)", "", "", ""],
]

FORMATS = [".png", ".webp", ".avif", ".tif", ".gif", ".bmp", ".heic", ".psd", ".jpg"]


# ─────────────────────────────────────────────────────────────── helpers

def rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None, radius=None, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.75)
    s.shadow.inherit = False
    if radius is not None:
        s.adjustments[0] = radius
    if name:
        s.name = name
    return s


def runs_into(p, para, size, color, bold, font):
    for t, opts in ([(para, {})] if isinstance(para, str) else para):
        r = p.add_run()
        r.text = t
        f = r.font
        f.name = opts.get("font", font)
        f.size = Pt(opts.get("size", size))
        f.bold = opts.get("bold", bold)
        f.color.rgb = opts.get("color", color)
        rPr = r._r.get_or_add_rPr()
        if opts.get("spacing"):
            rPr.set("spc", str(int(opts["spacing"] * 100)))
        if opts.get("strike"):
            rPr.set("strike", "sngStrike")


def text(slide, x, y, w, h, paras, size=14, color=INK, bold=False, font=FONT, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, after=0, spacing=None, bullets=False, name=None):
    """`paras` is a string or a list of paragraphs; a paragraph is a string or
    a list of (text, {options}) runs."""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    for i, para in enumerate(paras if isinstance(paras, list) else [paras]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(after)
        if spacing:
            para = [(para, {"spacing": spacing})] if isinstance(para, str) else para
        runs_into(p, para, size, color, bold, font)
        if bullets:
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(Emu(Inches(0.22))))
            pPr.set("indent", str(-Emu(Inches(0.22))))
            pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
            pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "•"}))
    return box


def label_in(shape, para, size, color, bold=False, font=FONT, align=PP_ALIGN.CENTER):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, line in enumerate(para.split("\n") if isinstance(para, str) else [para]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        runs_into(p, line, size if i == 0 else size * 0.6, color, bold if i == 0 else False, font)


def circle(slide, x, y, d, number, fill=BLUE, color=WHITE, size=14):
    c = rect(slide, x, y, d, d, fill, shape=MSO_SHAPE.OVAL, name=f"Number {number}")
    label_in(c, str(number), size, color, bold=True)
    return c


def header(slide, T, kicker, title, sub=None):
    text(slide, M, 0.42, 9, 0.25, kicker, size=11, color=MUTED, bold=True, spacing=1.5)
    text(slide, M, 0.68, W - 2 * M, 0.6, title, size=30, color=BLUE, bold=True)
    if sub:
        text(slide, M, 1.32, W - 2 * M, 0.5, sub, size=14, color=MUTED)


def logo(slide, path, x, y, w):
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), width=Inches(w))
    pic.name = "Lyreco logo"
    return pic


def footer(slide, T, number):
    text(slide, M, 7.05, 5, 0.25, T["page"], size=9.5, color=MUTED)
    lw = 0.85
    logo(slide, LOGO_ON_WHITE, W - M - lw, 6.97, lw)


def _border(cell, color=XL_GRID, width=6350):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = etree.SubElement(tcPr, qn(tag), w=str(width), cap="flat", cmpd="sng", algn="ctr")
        fill = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(fill, qn("a:srgbClr"), val=color)


def excel(slide, x, y, widths, rows, mono_cols=(), result_col=None, size=10, row_h=0.3, caption=None):
    """An example sheet in Excel's own look: grey header, row numbers, grid,
    and green or red Result cells."""
    if caption:
        text(slide, x, y - 0.32, 8, 0.25, caption, size=10.5, color=MUTED, font=MONO)
    widths = [0.38] + list(widths)
    shape = slide.shapes.add_table(len(rows), len(widths), Inches(x), Inches(y),
                                   Inches(sum(widths)), Inches(row_h * len(rows)))
    tbl = shape.table
    # No built-in table style: every fill and border below is Excel's.
    tbl._tbl.tblPr.set("firstRow", "0")
    tbl._tbl.tblPr.set("bandRow", "0")
    style = tbl._tbl.tblPr.find(qn("a:tableStyleId"))
    if style is None:
        style = etree.SubElement(tbl._tbl.tblPr, qn("a:tableStyleId"))
    style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    for i, w in enumerate(widths):
        tbl.columns[i].width = Inches(w)
    for r, row in enumerate(rows):
        tbl.rows[r].height = Inches(row_h)
        for c, value in enumerate([("" if r == 0 else str(r + 1))] + list(row)):
            cell = tbl.cell(r, c)
            _border(cell)
            cell.margin_left = cell.margin_right = Inches(0.06)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            fill = None
            color, bold, font = INK, False, FONT
            if r == 0:
                fill, bold = XL_HEAD, True
            elif c == 0:
                fill, color = XL_INDEX, MUTED
            elif result_col is not None and c - 1 == result_col and value:
                fill = XL_FAIL if value.startswith("Failed") else XL_OK
            elif c - 1 in mono_cols:
                font = MONO
            if r > 0 and result_col is None and c > 2 and value:
                color = RED   # the report's problems are red
            if fill is not None:
                cell.fill.solid()
                cell.fill.fore_color.rgb = fill
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c == 0 else PP_ALIGN.LEFT
            cell.text_frame.word_wrap = True
            runs_into(p, value, size - (0.5 if font == MONO else 0), color, bold, font)
    return shape


# ──────────────────────────────────────────────────────────────── slides

def ImageReader_size(path):
    """(width, height) in pixels of a PNG, read from its header."""
    with open(path, "rb") as f:
        head = f.read(24)
    return int.from_bytes(head[16:20], "big"), int.from_bytes(head[20:24], "big")


def slide_title(prs, T):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    rect(s, 0, 0, W, H, NAVY, name="Background")
    logo(s, LOGO_ON_BLUE, M, 0.45, 1.5)
    text(s, M, 1.45, 6.0, 0.3, T["eyebrow"], size=10.5, color=ON_NAVY, bold=True, spacing=1.2)
    text(s, M, 1.8, 6.0, 1.5, ["Assets Converter", "for STEP"], size=42, color=WHITE, bold=True)
    text(s, M, 3.4, 5.9, 1.4, T["lead"], size=15, color=WHITE)
    y = 4.95
    for i, (num, label) in enumerate(T["facts"]):
        x = M + i * 2.0
        text(s, x, y, 1.8, 0.75, num, size=44, color=GREEN, bold=True)
        text(s, x, y + 0.8, 1.8, 0.6, label, size=12, color=ON_NAVY)
    text(s, M, 6.75, 6, 0.35, [[("A GREAT WORKING DAY. ", {}), ("DELIVERED.", {"color": GREEN})]],
         size=13, color=WHITE, bold=True, spacing=1.5)
    sw, sh = ImageReader_size(SHOT)
    w = min(5.9, 5.7 * sw / sh)
    h = w * sh / sw
    pic = s.shapes.add_picture(str(SHOT), Inches(W - M - w), Inches((H - h) / 2), Inches(w), Inches(h))
    pic.name = "Screenshot of the tool"
    pic.line.color.rgb = WHITE
    pic.line.width = Pt(3)


def slide_steps(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["steps_kicker"], T["steps_title"])
    gap = 0.25
    cw = (W - 2 * M - 4 * gap) / 5
    top, ch = 1.6, 4.85
    for i, (title, desc, out) in enumerate(T["steps"]):
        x = M + i * (cw + gap)
        rect(s, x, top, cw, ch, PALE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name=f"Step {i + 1}")
        circle(s, x + 0.25, top + 0.3, 0.55, i + 1, size=18)
        text(s, x + 0.25, top + 1.05, cw - 0.45, 0.75, title, size=17, color=BLUE, bold=True)
        text(s, x + 0.25, top + 1.8, cw - 0.45, 2.0, desc, size=12.5, color=INK)
        text(s, x + 0.25, top + 3.75, cw - 0.4, 0.22, T["result"], size=9.5, color=MUTED, bold=True,
             spacing=1.2)
        text(s, x + 0.25, top + 4.0, cw - 0.4, 0.7, out.split("\n"), size=9.5, color=INK, font=MONO)
    text(s, M, 6.6, W - 2 * M, 0.3, T["steps_note"], size=12, color=MUTED)
    footer(s, T, n)


def slide_images(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["img_kicker"], T["img_title"], T["img_sub"])
    excel(s, M, 2.45, [0.95, 1.25, 1.2, 3.1, 2.75], IMAGES_SHEET, mono_cols=(3,), result_col=4,
          size=10.5, row_h=0.36, caption=f"Rename_list.xlsx  ›  {T['sheet']} Images")
    # Rules under the sheet
    y = 5.45
    for i, (head, body) in enumerate(T["img_rules"]):
        x = M + (i % 2) * 4.7
        yy = y + (i // 2) * 0.66
        text(s, x, yy, 4.5, 0.7, [[(head, {"bold": True, "color": BLUE})], body], size=13)
    # What comes out
    px, pw = 10.4, W - M - 10.4
    rect(s, px, 2.13, pw, 4.62, SOFT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name="Output")
    text(s, px + 0.25, 2.3, pw - 0.5, 0.3, T["img_out_h"].upper(), size=10.5, color=BLUE, bold=True,
         spacing=1.2)
    text(s, px + 0.25, 2.65, pw - 0.5, 0.25, "1_Converted_images", size=10, color=MUTED, font=MONO)
    for i, name in enumerate(IMAGES_OUT):
        variant = name.startswith("20570128")
        text(s, px + 0.25, 3.05 + i * 0.36, pw - 0.5, 0.3,
             [[("✓ ", {"color": OK, "font": "Segoe UI Symbol"}), (name, {"bold": variant})]],
             size=12.5, font=MONO, color=BLUE if variant else INK)
    text(s, px + 0.25, 5.35, pw - 0.5, 1.2, T["img_out_note"], size=11.5, color=MUTED)
    footer(s, T, n)


def slide_pdfs(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["pdf_kicker"], T["pdf_title"], T["pdf_sub"])
    excel(s, M, 2.45, [0.85, 1.12, 0.5, 0.85, 0.5, 0.62, 0.45, 1.1, 2.75, 3.0], PDF_SHEET,
          mono_cols=(7, 8), result_col=9, size=9.5, row_h=0.28, caption=f"Rename_list.xlsx  ›  {T['sheet']} PDF")
    y = 5.05
    text(s, M, y, 5, 0.3, T["pdf_tree_h"].upper(), size=10.5, color=BLUE, bold=True, spacing=1.2)
    tree = [[("PDF\\Technical Sheet\\NL\\", {"bold": True})],
            "   TS_NLBX_20570139_2026-10-21.pdf", "   TS_NLBX_20570128_2026-10-21.pdf",
            "   TS_NLBX_20570117_2026-10-21.pdf",
            [("PDF\\Technical Sheet\\FR\\", {"bold": True})], "   TS_FRBX_20570139_2026-10-21.pdf  …"]
    text(s, M, y + 0.38, 5.4, 1.6, tree, size=10.5, font=MONO, color=INK)
    tx = 6.6
    text(s, tx, y, 6, 0.3, T["pdf_types_h"].upper(), size=10.5, color=BLUE, bold=True, spacing=1.2)
    colw = (W - M - tx) / 2
    for i, (code, name) in enumerate(PDF_TYPES):
        cx = tx + (i // 6) * colw
        cy = y + 0.38 + (i % 6) * 0.25
        text(s, cx, cy, colw - 0.1, 0.25, [[(code.ljust(5), {"font": MONO, "bold": True, "color": BLUE}),
                                             (name, {})]], size=10.5)
    text(s, W - M - 3, y, 3, 0.3, T["pdf_langs"], size=10.5, color=MUTED, align=PP_ALIGN.RIGHT)
    footer(s, T, n)


def slide_families(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["fam_kicker"], T["fam_title"], T["fam_sub"])
    gap = 0.3
    cw = (W - 2 * M - 3 * gap) / 4
    top = 2.05
    for i, (label, was, now) in enumerate(T["fam_stats"]):
        x = M + i * (cw + gap)
        rect(s, x, top, cw, 1.95, SOFT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=label)
        text(s, x + 0.3, top + 0.25, cw - 0.6, 0.3, label.upper(), size=10.5, color=MUTED, bold=True,
             spacing=1.2)
        text(s, x + 0.3, top + 0.55, cw - 0.6, 1.0, now, size=60, color=BLUE, bold=True)
        text(s, x + 0.3, top + 1.5, cw - 0.6, 0.3,
             [[(was, {"strike": True}), ("  " + T["by_hand"], {})]], size=12, color=MUTED)
    y = 4.4
    half = (W - 2 * M - 0.6) / 2
    text(s, M, y, half, 0.3, T["fam_how_h"].upper(), size=10.5, color=BLUE, bold=True, spacing=1.2)
    for i, line in enumerate(T["fam_how"]):
        circle(s, M, y + 0.45 + i * 0.68, 0.36, i + 1, size=11)
        text(s, M + 0.55, y + 0.47 + i * 0.68, half - 0.55, 0.62, line, size=13.5)
    x2 = M + half + 0.6
    text(s, x2, y, half, 0.3, T["fam_more_h"].upper(), size=10.5, color=BLUE, bold=True, spacing=1.2)
    text(s, x2, y + 0.45, half, 2.0, T["fam_more"], size=13.5, bullets=True, after=8)
    footer(s, T, n)


def slide_quality(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["q_kicker"], T["q_title"], T["q_sub"])
    gap = 0.25
    cw = (W - 2 * M - 2 * gap) / 3
    top = 2.05
    for i, (head, body) in enumerate(T["checks"]):
        x = M + (i % 3) * (cw + gap)
        y = top + (i // 3) * 0.95
        rect(s, x, y, cw, 0.8, PALE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1, name=head)
        text(s, x + 0.2, y + 0.1, 0.4, 0.6, "✓", size=22, color=OK, bold=True, font="Segoe UI Symbol",
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 0.65, y + 0.1, cw - 0.8, 0.62, [[(head, {"bold": True, "color": BLUE})], body],
             size=12.5, anchor=MSO_ANCHOR.MIDDLE)
    excel(s, M, 4.5, [0.9, 1.45, 1.5, 1.9, 1.3, 2.6, 2.1], WARNINGS_SHEET, mono_cols=(1,),
          size=10, row_h=0.4, caption=T["q_table_h"])
    footer(s, T, n)


def slide_formats(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["fmt_kicker"], T["fmt_title"])
    top = 1.65
    chip_w, chip_h, gap = 1.25, 0.55, 0.15
    for i, ext in enumerate(FORMATS):
        x = M + (i % 3) * (chip_w + gap)
        y = top + (i // 3) * (chip_h + gap)
        chip = rect(s, x, y, chip_w, chip_h, WHITE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, line=LINE, radius=0.15)
        label_in(chip, ext, 16, INK, font=MONO)
    ax = M + 3 * (chip_w + gap) + 0.15
    arrow = rect(s, ax, top + 0.62, 0.9, 0.7, BLUE, shape=MSO_SHAPE.RIGHT_ARROW, name="Arrow")
    ox = ax + 1.2
    out = rect(s, ox, top, 3.3, 1.95, BLUE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08, name="Output")
    label_in(out, T["fmt_out"], 36, WHITE, bold=True)
    text(s, ox + 3.6, top + 0.1, W - M - ox - 3.6, 1.9, T["fmt_note"], size=14, color=MUTED,
         anchor=MSO_ANCHOR.MIDDLE)
    y = 4.15
    text(s, M, y, 6, 0.3, T["safe_h"].upper(), size=10.5, color=BLUE, bold=True, spacing=1.2)
    gap = 0.3
    cw = (W - 2 * M - 2 * gap) / 3
    for i, (head, body) in enumerate(T["safe"]):
        x = M + i * (cw + gap)
        rect(s, x, y + 0.45, cw, 1.8, SOFT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=head)
        text(s, x + 0.3, y + 0.7, cw - 0.6, 1.8, [[(head, {"bold": True, "color": BLUE, "size": 17})], body],
             size=13.5, after=6)
    footer(s, T, n)


def cards(s, top, items, height):
    """Three (or two) soft cards side by side: a bold title and a body."""
    gap = 0.3
    cw = (W - 2 * M - (len(items) - 1) * gap) / len(items)
    for i, (head, body) in enumerate(items):
        x = M + i * (cw + gap)
        rect(s, x, top, cw, height, SOFT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name=head)
        yield x, cw, head, body


def slide_modes(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["mode_kicker"], T["mode_title"], T["mode_sub"])
    items = [(head, (name, lines)) for head, name, lines in T["modes"]]
    for x, cw, head, (name, lines) in cards(s, 2.05, items, 4.15):
        text(s, x + 0.35, 2.3, cw - 0.7, 0.45, head, size=22, color=BLUE, bold=True)
        chip = rect(s, x + 0.35, 2.9, cw - 0.7, 0.5, WHITE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, line=LINE,
                    radius=0.15, name=name)
        label_in(chip, name, 14, INK, font=MONO)
        text(s, x + 0.35, 3.7, cw - 0.7, 2.4, lines, size=14, bullets=True, after=8)
    text(s, M, 6.45, W - 2 * M, 0.3, T["mode_note"], size=12, color=MUTED)
    footer(s, T, n)


def slide_tidy(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["tidy_kicker"], T["tidy_title"])
    for i, (x, cw, head, body) in enumerate(cards(s, 1.6, T["tidy"], 2.45)):
        circle(s, x + 0.25, 1.8, 0.45, i + 1, size=15)
        text(s, x + 0.85, 1.83, cw - 1.1, 0.4, head, size=18, color=BLUE, bold=True)
        text(s, x + 0.25, 2.45, cw - 0.5, 1.6, body, size=12.5)
    a, b = T["tidy_shots"]
    shot(s, "cleanup.png", M, 4.3, h=1.85, caption=a)
    shot(s, "cleanup_confirm.png", M + 4.4, 4.3, h=1.85, caption=b)
    text(s, M + 7.7, 4.3, W - 2 * M - 7.7, 1.8, T["tidy_note"], size=12.5, color=MUTED)
    footer(s, T, n)


def shot(s, name, x, y, w=None, h=None, caption=None):
    """A screenshot from manual/shots with a thin frame, sized by width or
    height, and a caption under it. Returns its bottom edge."""
    path = SHOTS / name
    pw, ph = ImageReader_size(path)
    if w is None:
        w = h * pw / ph
    h = w * ph / pw
    pic = s.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = name
    pic.line.color.rgb = LINE
    pic.line.width = Pt(0.75)
    if caption:
        text(s, x, y + h + 0.06, max(w, 3.0), 0.25, caption, size=10.5, color=MUTED)
    return y + h + (0.35 if caption else 0)


def slide_excel(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["xl_kicker"], T["xl_title"])
    a, b = T["xl_shots"]
    y = shot(s, "excel_images.png", M, 1.75, w=W - 2 * M, caption=a)
    shot(s, "excel_pdf.png", M, y + 0.3, w=W - 2 * M, caption=b)
    footer(s, T, n)


def slide_in_tool(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["tool_kicker"], T["tool_title"])
    a, b, c, d = T["tool_shots"]
    y = shot(s, "step2.png", M, 1.6, w=7.3, caption=a)
    shot(s, "step5.png", M, y + 0.25, w=7.3, caption=b)
    x = M + 7.7
    y = shot(s, "explorer_pdf.png", x, 1.6, w=W - M - x, caption=c)
    shot(s, "explorer_zip.png", x, y + 0.25, w=W - M - x, caption=d)
    footer(s, T, n)


def slide_converted(prs, T, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    header(s, T, T["conv_kicker"], T["conv_title"])
    a, b, c = T["conv_shots"]
    shot(s, "messages.png", M, 1.6, w=7.2, caption=a)
    shot(s, "convert_info.png", M + 7.6, 1.6, w=W - 2 * M - 7.6, caption=b)
    shot(s, "excel_warnings.png", M, 4.25, w=W - 2 * M, caption=c)
    footer(s, T, n)


def slide_end(prs, T):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    rect(s, 0, 0, W, H, NAVY, name="Background")
    text(s, M, 0.95, 8, 0.9, T["end_title"], size=40, color=WHITE, bold=True)
    logo(s, LOGO_ON_BLUE, W - M - 1.8, 0.8, 1.8)
    gap = 0.35
    cw = (W - 2 * M - 2 * gap) / 3
    for i, (head, body) in enumerate(T["end"]):
        x = M + i * (cw + gap)
        circle(s, x, 2.35, 0.6, i + 1, fill=GREEN, color=NAVY, size=20)
        text(s, x, 3.2, cw - 0.2, 0.5, head, size=20, color=WHITE, bold=True)
        text(s, x, 3.75, cw - 0.2, 1.6, body, size=14, color=ON_NAVY)
    text(s, M, 6.3, 9, 0.5, [[("A GREAT WORKING DAY. ", {}), ("DELIVERED.", {"color": GREEN})]],
         size=22, color=WHITE, bold=True, spacing=1.5)
    text(s, W - M - 4, 6.45, 4, 0.3, "Lyreco Benelux · Product Content", size=11, color=ON_NAVY,
         align=PP_ALIGN.RIGHT)


def build(lang, path):
    T = TEXT[lang]
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    prs.core_properties.title = "Assets Converter for STEP"
    prs.core_properties.author = "Lyreco Benelux - Product Content"
    slide_title(prs, T)
    slide_steps(prs, T, 2)
    slide_images(prs, T, 3)
    slide_pdfs(prs, T, 4)
    slide_excel(prs, T, 5)
    slide_modes(prs, T, 6)
    slide_in_tool(prs, T, 7)
    slide_families(prs, T, 8)
    slide_quality(prs, T, 9)
    slide_converted(prs, T, 10)
    slide_formats(prs, T, 11)
    slide_tidy(prs, T, 12)
    slide_end(prs, T)
    prs.save(path)
    print(f"written {path.name}")


if __name__ == "__main__":
    for lang in ("EN", "NL"):
        build(lang, HERE / f"Assets_Converter_for_STEP_presentation_{lang}.pptx")
