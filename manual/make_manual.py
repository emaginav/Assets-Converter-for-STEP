r"""
Builds the user manual of Assets Converter for STEP as two PDFs, Dutch and
English, with bookmarks per chapter, and a one-page quick guide in both
languages. Run make_manual.bat rather than this.

    python make_manual.py [output folder]

Without a folder the PDFs land in manual\ itself, next to this script. They
are never written to the users' Teams folder directly: the maintainer reads
them through first and copies them to ___TOOLS\Assets Converter for STEP, next
to the exe, by hand.
The manuals carry no version number, so a release only makes them again when
the text changes. The exe's name is written with an ellipsis for the number:
colleagues are told to take the highest one.

app.png is a screenshot of the window (steps 1 to 3 and the messages). Replace
it when the window changes; its size is read from the file.
"""
import sys
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (CondPageBreak, Image, KeepTogether, ListFlowable, ListItem,
                                PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle)

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE
OUT.mkdir(parents=True, exist_ok=True)
SHOT = HERE / "app.png"

pdfmetrics.registerFont(TTFont("Segoe", r"C:\Windows\Fonts\segoeui.ttf"))
pdfmetrics.registerFont(TTFont("Segoe-Bold", r"C:\Windows\Fonts\segoeuib.ttf"))
pdfmetrics.registerFont(TTFont("Segoe-Italic", r"C:\Windows\Fonts\segoeuii.ttf"))
pdfmetrics.registerFont(TTFont("Consolas", r"C:\Windows\Fonts\consola.ttf"))
pdfmetrics.registerFontFamily("Segoe", normal="Segoe", bold="Segoe-Bold",
                              italic="Segoe-Italic", boldItalic="Segoe-Bold")

BLUE = colors.HexColor("#2d2e87")
GREEN = colors.HexColor("#9ac31c")
TEXT = colors.HexColor("#2a3a4e")
MUTED = colors.HexColor("#4a6280")
SOFT = colors.HexColor("#eaeaf3")
BORDER = colors.HexColor("#e0e8f0")
TIP_BG = colors.HexColor("#f1f7e4")
WARN_BG = colors.HexColor("#fff4e5")
WARN = colors.HexColor("#a63a00")
# Excel's own look, for the examples of the list.
XL_HEAD = colors.HexColor("#d9d9d9")
XL_INDEX = colors.HexColor("#f3f3f3")
XL_GRID = colors.HexColor("#c8c8c8")
XL_OK = colors.HexColor("#e2efda")
XL_SKIP = colors.HexColor("#fff2cc")
XL_FAIL = colors.HexColor("#f8cbad")

S = {
    "title": ParagraphStyle("title", fontName="Segoe-Bold", fontSize=26, leading=31, textColor=BLUE),
    "subtitle": ParagraphStyle("subtitle", fontName="Segoe", fontSize=13, leading=18, textColor=MUTED),
    "caption": ParagraphStyle("caption", fontName="Segoe", fontSize=9, leading=12.5, textColor=MUTED),
    # No keepWithNext: it moves a heading along with a whole long table.
    # keep_headings() keeps headings off the bottom of a page instead.
    "h1": ParagraphStyle("h1", fontName="Segoe-Bold", fontSize=16, leading=21, textColor=BLUE,
                         spaceBefore=14, spaceAfter=6),
    "h2": ParagraphStyle("h2", fontName="Segoe-Bold", fontSize=12, leading=16, textColor=BLUE,
                         spaceBefore=10, spaceAfter=4),
    "p": ParagraphStyle("p", fontName="Segoe", fontSize=10, leading=14.5, textColor=TEXT,
                        spaceAfter=5, alignment=TA_LEFT),
    "cell": ParagraphStyle("cell", fontName="Segoe", fontSize=9, leading=12.5, textColor=TEXT),
    "cellb": ParagraphStyle("cellb", fontName="Segoe-Bold", fontSize=9, leading=12.5, textColor=BLUE),
    "xl": ParagraphStyle("xl", fontName="Segoe", fontSize=8, leading=10.5, textColor=colors.black),
    "xlb": ParagraphStyle("xlb", fontName="Segoe-Bold", fontSize=8, leading=10.5, textColor=colors.black),
    "xli": ParagraphStyle("xli", fontName="Segoe", fontSize=7.5, leading=10.5, textColor=MUTED,
                          alignment=1),
    "box": ParagraphStyle("box", fontName="Segoe", fontSize=9.5, leading=13.5, textColor=TEXT),
    "toc": ParagraphStyle("toc", fontName="Segoe", fontSize=10.5, leading=17, textColor=TEXT),
}


def code(text):
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return f'<font name="Consolas" size="9">{text}</font>'


def xcode(text):
    """code() for the example sheets, whose cells use a smaller font."""
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return f'<font name="Consolas" size="7.5">{text}</font>'


def p(text, style="p"):
    return Paragraph(text, S[style])


class Heading(Paragraph):
    """A heading that also becomes a bookmark in the PDF's side panel."""
    count = 0

    def __init__(self, text, style, level):
        super().__init__(text, S[style])
        self.level = level
        self.title = text.replace("&amp;", "&")
        Heading.count += 1
        self.key = f"h{Heading.count}"

    def draw(self):
        super().draw()
        self.canv.bookmarkPage(self.key)
        self.canv.addOutlineEntry(self.title, self.key, level=self.level, closed=False)


def bullets(items, numbered=False):
    return ListFlowable(
        [ListItem(p(i), leftIndent=14, value=n + 1 if numbered else None)
         for n, i in enumerate(items)],
        bulletType="1" if numbered else "bullet", start=1 if numbered else None,
        bulletFontName="Segoe-Bold" if numbered else "Segoe", bulletFontSize=10 if numbered else 8,
        bulletColor=BLUE, leftIndent=16, bulletDedent=12, spaceAfter=6)


def table(rows, widths, header=True):
    data = [[p(c, "cellb" if (header and r == 0) or c_i == 0 else "cell")
             for c_i, c in enumerate(row)] for r, row in enumerate(rows)]
    t = Table(data, colWidths=[w * mm for w in widths], repeatRows=1 if header else 0)
    style = [("GRID", (0, 0), (-1, -1), 0.5, BORDER), ("VALIGN", (0, 0), (-1, -1), "TOP"),
             ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
             ("LEFTPADDING", (0, 0), (-1, -1), 6), ("RIGHTPADDING", (0, 0), (-1, -1), 6)]
    if header:
        style.append(("BACKGROUND", (0, 0), (-1, 0), SOFT))
    t.setStyle(TableStyle(style))
    return KeepTogether([t, Spacer(1, 8)]) if len(rows) < 9 else t


def sheet(rows, widths, caption=None, results=None):
    """An example of the Excel list, drawn the way Excel shows it: column
    letters on top, row numbers on the left, the header row in grey.
    `results` colours the last column per data row: ok, skip or fail."""
    letters = [""] + [chr(65 + i) for i in range(len(widths))]
    data = [[p(c, "xli") for c in letters]]
    for r, row in enumerate(rows, start=1):
        style = "xlb" if r == 1 else "xl"
        data.append([p(str(r), "xli")] + [p(c, style) for c in row])
    t = Table(data, colWidths=[7 * mm] + [w * mm for w in widths])
    style = [("GRID", (0, 0), (-1, -1), 0.4, XL_GRID), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
             ("BACKGROUND", (0, 0), (-1, 0), XL_INDEX), ("BACKGROUND", (0, 0), (0, -1), XL_INDEX),
             ("BACKGROUND", (1, 1), (-1, 1), XL_HEAD),
             ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
             ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3)]
    for r, kind in enumerate(results or [], start=2):
        if kind:
            style.append(("BACKGROUND", (-1, r), (-1, r),
                          {"ok": XL_OK, "skip": XL_SKIP, "fail": XL_FAIL}[kind]))
    t.setStyle(TableStyle(style))
    parts = [Spacer(1, 2), t]
    if caption:
        parts += [Spacer(1, 3), p(caption, "caption")]
    return KeepTogether(parts + [Spacer(1, 8)])


def box(title, text, kind="tip"):
    bg, fg = (TIP_BG, colors.HexColor("#2e7d32")) if kind == "tip" else (WARN_BG, WARN)
    content = [Paragraph(f'<font name="Segoe-Bold" color="#{fg.hexval()[2:]}">{title}</font>', S["box"]),
               Spacer(1, 2)]
    content += [Paragraph(t, S["box"]) for t in (text if isinstance(text, list) else [text])]
    t = Table([[content]], colWidths=[170 * mm])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), bg),
                           ("LINEBEFORE", (0, 0), (0, -1), 3, fg),
                           ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                           ("TOPPADDING", (0, 0), (-1, -1), 7), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
    return KeepTogether([Spacer(1, 3), t, Spacer(1, 8)])


def page_frame(footer):
    def draw(canvas, doc):
        w, h = A4
        canvas.saveState()
        canvas.setFillColor(BLUE)
        canvas.rect(0, h - 12 * mm, w, 12 * mm, stroke=0, fill=1)
        canvas.setFillColor(GREEN)
        canvas.rect(0, h - 13.2 * mm, w, 1.2 * mm, stroke=0, fill=1)
        canvas.setFillColor(colors.white)
        canvas.setFont("Segoe-Bold", 10)
        canvas.drawString(20 * mm, h - 7.8 * mm, "Assets Converter for STEP")
        canvas.setFillColor(MUTED)
        canvas.setFont("Segoe", 8.5)
        canvas.drawString(20 * mm, 10 * mm, footer)
        canvas.drawRightString(w - 20 * mm, 10 * mm, str(doc.page))
        canvas.restoreState()
    return draw


def tree(lines):
    text = "<br/>".join("&nbsp;" * (4 * depth) + code(t) for depth, t in lines)
    t = Table([[Paragraph(text, S["box"])]], colWidths=[170 * mm])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), SOFT),
                           ("LEFTPADDING", (0, 0), (-1, -1), 10),
                           ("TOPPADDING", (0, 0), (-1, -1), 7),
                           ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
    return KeepTogether([t, Spacer(1, 8)])


def build(path, T):
    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=20 * mm, rightMargin=20 * mm,
                            topMargin=22 * mm, bottomMargin=18 * mm, title=T["doc_title"],
                            author="Lyreco Benelux - Product Content", subject=T["subtitle"])
    story = [Spacer(1, 10 * mm), p(T["doc_title"], "title"), Spacer(1, 3), p(T["subtitle"], "subtitle"),
             Spacer(1, 8 * mm)]
    story.append(p(T["toc_head"], "h2"))
    story += [p(f'<font color="#2d2e87"><b>{n + 1}</b></font>&nbsp;&nbsp;&nbsp;{t}', "toc")
              for n, t in enumerate(T["toc"])]
    story.append(Spacer(1, 8 * mm))
    body = []
    for block in T["body"]:
        kind = block[0]
        if kind == "h1":
            body.append(Heading(block[1], "h1", 0))
        elif kind == "h2":
            body.append(Heading(block[1], "h2", 1))
        else:
            body.append(flowable(block))
    story += keep_headings(body)
    frame = page_frame(T["footer"])

    def first(canvas, doc):
        frame(canvas, doc)
        canvas.showOutline()      # open with the bookmarks panel visible

    doc.build(story, onFirstPage=first, onLaterPages=frame)


def keep_headings(flowables):
    """Makes sure a heading never ends a page. The style's keepWithNext does
    not do that when the next block is a table already held together by
    KeepTogether, hence by hand:
      - a short block (one held together, such as a table or an example)
        becomes one KeepTogether with the heading(s) above it;
      - before a longer block (a long table, a list) the heading starts a new
        page only when less than HEADING_ROOM is left, so a two-page table
        does not leave a page empty by moving along as a whole."""
    out, pending = [], []
    for f in flowables:
        if isinstance(f, Heading):
            pending.append(f)
            continue
        if pending and isinstance(f, KeepTogether):
            f = KeepTogether(pending + list(f._content))
        elif pending:
            out += [CondPageBreak(HEADING_ROOM)] + pending
        pending = []
        out.append(f)
    return out + pending


HEADING_ROOM = 45 * mm


def flowable(block):
    """The flowable for one block of the body, other than a heading."""
    kind = block[0]
    if kind == "p":
        return p(block[1])
    if kind == "bullets":
        return bullets(block[1])
    if kind == "steps":
        return bullets(block[1], numbered=True)
    if kind == "table":
        return table(block[1], block[2])
    if kind == "sheet":
        return sheet(*block[1:])
    if kind == "tip":
        return box(block[1], block[2], "tip")
    if kind == "warn":
        return box(block[1], block[2], "warn")
    if kind == "tree":
        return tree(block[1])
    if kind == "img":
        # ("img", caption) is the window; ("img", caption, file, width in mm)
        # one of the screenshots in shots/ (make_screenshots.py).
        path = HERE / block[2] if len(block) > 2 else SHOT
        width = (block[3] if len(block) > 3 else 140) * mm
        w, h = ImageReader(str(path)).getSize()
        img = Image(str(path), width=width, height=width * h / w)
        return KeepTogether([Spacer(1, 4), img, Spacer(1, 3), p(block[1], "caption"), Spacer(1, 6)])
    if kind == "pagebreak":
        return PageBreak()
    raise ValueError(f"unknown block {kind!r}")


TOOLS = r"PRODUCT CONTENT\___TOOLS\Assets Converter for STEP"
# Shared with its version number, so everyone sees which one they have; the
# manual leaves the number out, so it does not go stale with every release.
EXE = "Assets_Converter_for_STEP_v….exe"
LIST = "Rename_list.xlsx"

# The document types, as in the STEP naming convention, with the folder each
# goes to in Assets_downloads\PDF (supplier_files.PDF_FOLDERS).
DOC_TYPES = [
    ("DOC", "Declaration Of Conformity (EC attest)", "Declaration Of Conformity"),
    ("EPD", "Environmental Product Declaration", "Environmental Product Declaration"),
    ("FC", "Food Contact", "Food Contact"),
    ("FNIS", "Food Nutritional Info Sheet", "Food Nutrition Info Sheet"),
    ("GWP", "Global Warming Potential", "Global Warming Potential"),
    ("GTC", "Green Tree Certificate", "Green Tree Certificate"),
    ("IFU", "Instruction for Use", "Instruction for Use"),
    ("PEF", "Product Environmental Footprint", "Product Environmental Footprint"),
    ("SVHC", "REACH Declaration for SVHC", "Reach SVHC"),
    ("SDS", "Safety Data Sheet", "Safety Data Sheet"),
    ("SC", "Size Charts", "Size Chart"),
    ("TS", "Technical Sheet", "Technical Sheet"),
]

FRISTADS = "https://www.fristads.com/…/115699-545_f545_"

# Example sheets, shared by both languages: only file names and codes.
IMAGES_HEAD = ["SAP Code", "PG ID", "Image number", "Source", "New name", "Result"]
IMAGES_W = [16, 21, 17, 52, 19, 45]
PDF_HEAD = ["SAP Code", "PG ID", "Type", "Language", "Year", "Month", "Day", "URL", "DOC name", "Result"]
PDF_W = [16, 19, 9, 16, 9, 12, 8, 16, 30, 28]


def images_simple(ok_texts):
    return [IMAGES_HEAD,
             ["13169385", "", "1", xcode("https://zollwebstore.com/…/cache/…/8900-0807-01_full.jpg"), "",
              ok_texts[0]],
             ["14731396", "", "0", xcode("24-185_d0.jpg"), "", "OK"],
             ["14731385", "", "0", xcode("24-185_d0.jpg"), "", "OK"],
             ["17974475", "", "", xcode("https://www.example.com/cabinet.png"), xcode("17974475_d2"),
              ok_texts[1]],
             ["7304303", "", "0", xcode("https://www.edge-safety.eu/…/V20-WINX.jpg"), "",
              ok_texts[2]]]


def images_variants(from_text, missing_text):
    return [IMAGES_HEAD,
             ["20570139", "PG_23029680", "0", xcode(FRISTADS + "front_01.psd"), "", "OK"],
             ["20570139", "PG_23029680", "1", xcode(FRISTADS + "back_01.psd"), "", "OK"],
             ["20570139", "PG_23029680", "2", xcode(FRISTADS + "close-up_01.psd"), "", "OK"],
             ["20570128", "PG_23029680", "", "", "", from_text],
             ["20570117", "PG_23029680", "", "", "", from_text],
             ["7304303", "", "0", xcode("24-185_d0.jpg"), "", "OK"],
             ["21408672", "PG_25380301", "", "", "", missing_text]]


def pdf_example(from_text):
    return [PDF_HEAD,
             ["14731396", "", "SDS", "NLBX", "2026", "10", "21", xcode("https://…/sds_nl.pdf"),
              xcode("SDS_NLBX_14731396_2026-10-21.pdf"), "OK (PDF\\Safety Data Sheet\\NL)"],
             ["17206778", "PG_15155679", "TS", "ENBX", "2026", "10", "21", xcode("ts_en.pdf"),
              xcode("TS_ENBX_17206778_2026-10-21.pdf"), "OK (PDF\\Technical Sheet\\EN)"],
             ["17206767", "PG_15155679", "", "", "", "", "", "", "", from_text]]


def pdf_blocks():
    """One block per language, as people fill it in: the row with the URL,
    then the variants below it."""
    url = "https://…="
    rows = [PDF_HEAD]
    for lang, part in [("NLBX", "nl-NL"), ("FRBX", "fr-FR")]:
        folder = "\\" + lang[:2]
        rows.append(["20570139", "PG_23029680", "TS", lang, "2026", "10", "21", xcode(url + part),
                     xcode(f"TS_{lang}_20570139_2026-10-21.pdf"),
                     f"OK (PDF\\Technical Sheet{folder})"])
        for sap in ("20570128", "20570117"):
            rows.append([sap, "PG_23029680", "", "", "", "", "", "", "",
                         f"OK (…{folder}; from 20570139, PG_23029680)"])
    return rows


# ─────────────────────────────────────────────────────────────── Nederlands
NL = {
    "doc_title": "Handleiding Assets Converter for STEP",
    "subtitle": "Productafbeeldingen en documenten klaarmaken voor STEP, "
                "van leverancierslink tot zip",
    "footer": "Lyreco Benelux · Product Content · Handleiding Assets Converter for STEP",
    "toc_head": "Inhoud",
    "toc": ["Wat doet de tool?", "Wat heb je nodig?", "Je mappen", "De eerste keer starten",
            "Werken op je eigen harde schijf (aanbevolen)", "Stap voor stap: één ronde",
            "Werken met de Excel-lijst", "Varianten met een PG ID", "Documenten (PDF)",
            "Het rapport en de Asset Guidelines", "Problemen oplossen", "Goed om te weten"],
    "body": [
        ("h1", "1  Wat doet de tool?"),
        ("p", "Assets Converter for STEP is een klein Windows-programma dat productafbeeldingen en "
              "leveranciersdocumenten klaarmaakt voor STEP. Je hebt geen Python of installatie nodig: het is "
              "één bestand dat je dubbelklikt. Je klikt de stappen van boven naar onder af:"),
        ("table", [["Stap", "Wat gebeurt er?"],
                   ["1  Kies je map", "Je kiest je eigen persoonsmap. De tool onthoudt die voor de volgende keer."],
                   ["2  Download & rename", "Je vult één Excel-lijst in. De tool haalt de afbeeldingen op (via een "
                    "link of als bestand), geeft ze hun SAP-naam en zet ze in " + code("2_Image_Downloads")
                    + ". Varianten met dezelfde PG ID krijgen automatisch dezelfde beelden. Met <b>Download "
                    "PDFs</b> doe je hetzelfde voor documenten."],
                   ["3  Convert images", "Alles wordt een .jpg met witte achtergrond, verkleind tot maximaal "
                    "3000 px, gecontroleerd tegen de Lyreco Asset Guidelines, met een Excel-rapport."],
                   ["4  Make zip files", "De afbeeldingen worden gebundeld in zip-bestanden van maximaal 400 stuks."],
                   ["5  After uploading", "Zips die je in STEP hebt opgeladen, vink je af. Ze gaan naar "
                    + code("DONE") + "."]], [42, 128]),
        ("img", "De Assets Converter met stap 1 tot 3 en de meldingen onderaan. Stap 4, 5 en Clean up staan eronder; "
                "met het muiswiel of de schuifbalk scrol je ernaartoe."),
        ("h2", "Wat betekenen de kleuren?"),
        ("table", [["Titel van de stap", "Betekenis"],
                   ["<font color='#2d2e87'><b>Blauw</b></font>", "Nog te doen in deze ronde."],
                   ["<font color='#2e7d32'><b>Groen met een vinkje</b></font>", "Gelukt."],
                   ["<font color='#a63a00'><b>Oranje met een teller, bv. 84/87</b></font>",
                    "Deels gelukt: 84 van de 87 rijen of bestanden. Je kunt verder; de rest staat in de "
                    "meldingen en in de kolom Result."]], [62, 108]),
        ("p", "Voer je een stap opnieuw uit, dan worden de stappen erna weer blauw: je begint een nieuwe ronde. "
              "Stap 5 wordt pas groen als alle zips naar DONE verplaatst zijn."),
        ("p", "Stap 2 vervangt de Excel-macro's <b>RENAME.xlsm</b> en <b>Supplier downloader.xlsm</b>, met "
              "de tabbladen 'Create IMG name' en 'Create DOC name'. Je hoeft geen paden meer te kopiëren en "
              "geen formules meer te slepen: de tool kent je map en maakt de namen zelf."),

        ("h1", "2  Wat heb je nodig?"),
        ("bullets", [
            f"<b>Het programma</b>: {code(EXE)} in {code(TOOLS)}. Daar staan ook deze handleiding en de "
            "snelstart. Gebruik altijd het hoogste versienummer.",
            "<b>Je persoonsmap</b> in PRODUCT CONTENT, bijvoorbeeld " + code(r"PRODUCT CONTENT\Jan Peeters")
            + ", met daarin " + code(r"Assets_downloads\Images") + " en " + code(r"Assets_downloads\PDF") + ".",
            "<b>Excel</b>, voor de lijst in stap 2 en het rapport in stap 3.",
            "<b>Een export uit STEP</b> met de kolommen SAP Code en PG ID, als je met varianten werkt.",
            "<b>Internet</b>, alleen voor het downloaden via links in stap 2. Al de rest werkt ook offline.",
        ]),

        ("h1", "3  Je mappen"),
        ("p", "Iedereen heeft dezelfde mappen in " + code(r"<jouw naam>\Assets_downloads") + ". Ontbreekt er "
              "een map, dan maakt de tool ze zelf aan."),
        ("tree", [(0, r"Jan Peeters\Assets_downloads"), (1, "Images"),
                  (2, "0_Supplier_Downloads      Rename_list.xlsx en leveranciersbestanden"),
                  (3, "DONE                    verwerkte leveranciersbestanden"),
                  (2, "2_Image_Downloads         afbeeldingen met hun SAP-naam"),
                  (2, "1_Converted_images        .jpg's van de huidige ronde"),
                  (2, "3_ZIP_uploads_STEP        zips om op te laden"),
                  (3, "DONE                    opgeladen zips"),
                  (2, "4_Converted_Done          originelen (back-up)"),
                  (2, "5_Uploaded                archief van alles wat gezipt is"),
                  (1, "PDF"), (2, "Safety Data Sheet"), (3, "EN    FR    NL"),
                  (2, "Technical Sheet   …   (een map per documenttype)")]),
        ("table", [["Map", "Waarvoor?"],
                   [code("0_Supplier_Downloads"), "Leveranciersbestanden met hun eigen naam, en de lijst "
                    + code(LIST) + ". Na stap 2 gaan verwerkte bestanden naar " + code("DONE") + "."],
                   [code("2_Image_Downloads"), "Afbeeldingen met hun SAP-naam, in hun eigen formaat (.png, "
                    ".psd …), klaar om te converteren."],
                   [code("1_Converted_images"), "De .jpg's van de huidige ronde, tussen stap 3 en stap 4. "
                    "Hier kun je nog ingrijpen voor je zipt."],
                   [code("3_ZIP_uploads_STEP"), "De zips om op te laden in STEP. Opgeladen zips gaan naar "
                    + code("DONE") + "."],
                   [code("4_Converted_Done"), "Back-up van de originele bestanden na het converteren, op ware "
                    "grootte."],
                   [code("5_Uploaded"), "Archief van alle .jpg's die al gezipt zijn."],
                   [code(r"..\PDF"), "Naast " + code("Images") + ": de hernoemde documenten, per type en taal "
                    "(zie hoofdstuk 9)."]], [50, 120]),
        ("p", "De nummering volgt de oorspronkelijke mappenstructuur, niet de volgorde van werken: "
              "je werkt 0 → 2 → 1 → 3, en 4 en 5 zijn archief."),
        ("h2", "De weg van één afbeelding"),
        ("table", [["Na stap", "Waar staat het?"],
                   ["2  Download & rename", code(r"2_Image_Downloads\20570139.psd") + ": het origineel met zijn "
                    "SAP-naam."],
                   ["3  Convert images", code(r"1_Converted_images\20570139.jpg") + " (maximaal 3000 px). Het "
                    "origineel gaat naar " + code("4_Converted_Done") + "."],
                   ["4  Make zip files", "In een zip in " + code("3_ZIP_uploads_STEP") + "; de .jpg gaat naar "
                    + code("5_Uploaded") + "."],
                   ["5  After uploading", "De zip gaat naar " + code(r"3_ZIP_uploads_STEP\DONE") + "."]],
         [42, 128]),

        ("h1", "4  De eerste keer starten"),
        ("steps", [
            f"Dubbelklik op {code(EXE)}.",
            "Windows toont misschien een blauw scherm <b>\"Windows protected your PC\"</b>. Dat komt omdat het "
            "programma niet door een softwareleverancier ondertekend is. Klik op <b>More info</b> en dan op "
            "<b>Run anyway</b>. Mag dat niet op je laptop, vraag het dan aan IT.",
            "Klik bij stap 1 op <b>Browse…</b> en kies je persoonsmap (bv. " + code("Jan Peeters") + "). "
            "Je " + code("Images") + "-map kiezen mag ook.",
            "Onder de map zie je hoeveel afbeeldingen er in elke fase wachten.",
            "Is je scherm te klein voor alle stappen, dan verschijnt rechts een schuifbalk. De meldingen "
            "onderaan blijven altijd zichtbaar.",
        ]),
        ("pagebreak",),

        ("h1", "5  Werken op je eigen harde schijf (aanbevolen)"),
        ("p", "Je persoonsmap staat in Teams en wordt via OneDrive gesynchroniseerd. Dat werkt, maar alles "
              "wat de tool maakt, moet ook naar SharePoint: één ronde maakt al snel honderden MB aan beelden "
              "en zips, zeker met Photoshop-bestanden. Werk je liever lokaal, kopieer dan het programma en je "
              "persoonsmap naar je harde schijf."),
        ("h2", "Voordelen"),
        ("bullets", [
            "<b>Sneller.</b> Downloaden, converteren en zips gaan niet eerst via de synchronisatie naar "
            "SharePoint.",
            "<b>Geen vergrendelde Excel-lijst.</b> In een Teams-map vergrendelt Excel " + code(LIST)
            + " volledig zolang hij open staat. Lokaal heb je daar veel minder last van.",
            "<b>Geen synchronisatieproblemen</b>, zoals bestanden die nog niet gedownload zijn, conflicten of "
            "mappen die alleen-lezen worden.",
            "<b>Werkt zonder netwerk.</b> Alleen downloaden via links in stap 2 heeft internet nodig.",
            "<b>De gedeelde Teams-ruimte blijft opgeruimd</b>: geen grote bestanden van elke ronde.",
        ]),
        ("h2", "Stappenplan"),
        ("steps", [
            "Open de Verkenner en typ in de adresbalk " + code("%USERPROFILE%") + " en druk op Enter. "
            "Je zit nu in " + code(r"C:\Users\<jouw login>") + ".",
            "Maak daar een nieuwe map " + code("AssetsConverter") + ". Gebruik <b>niet</b> Documenten of "
            "Bureaublad: op een Lyreco-laptop worden die ook naar OneDrive gesynchroniseerd.",
            "Ga naar " + code(TOOLS) + " en kopieer " + code(EXE) + " naar " + code("AssetsConverter") + ".",
            "Ga naar PRODUCT CONTENT en kopieer je <b>hele persoonsmap</b> (bv. " + code("Jan Peeters")
            + ") naar " + code("AssetsConverter") + ". Kopieer de hele map, niet alleen " + code("Images")
            + ": de naam van de zip-bestanden komt van je persoonsmap, en de map " + code("PDF")
            + " staat naast " + code("Images") + ".",
            "Start " + code(EXE) + " uit " + code("AssetsConverter") + ". Het blauwe Windows-scherm kan "
            "opnieuw verschijnen: <b>More info</b> → <b>Run anyway</b>.",
            "<b>Belangrijk:</b> klik op <b>Browse…</b> en kies de persoonsmap in " + code("AssetsConverter")
            + ". De tool onthoudt anders je Teams-map en blijft daarin werken.",
            "Controleer dat het pad bij stap 1 begint met " + code(r"C:\Users\<jouw login>\AssetsConverter")
            + ". Klaar.",
        ]),
        ("p", "Je mappen zien er dan zo uit:"),
        ("tree", [(0, r"C:\Users\<jouw login>\AssetsConverter"), (1, EXE), (1, "Jan Peeters"),
                  (2, "Assets_downloads"), (3, "Images"), (4, "0_Supplier_Downloads  …  5_Uploaded"),
                  (3, "PDF")]),
        ("h2", "Waar moet je op letten?"),
        ("bullets", [
            "<b>Je lokale map heeft geen back-up in de cloud.</b> Laptop kapot of kwijt betekent werk kwijt. "
            "Kopieer na elke ronde terug wat het team nodig heeft (zie hieronder).",
            "<b>Collega's zien je voortgang niet</b> in Teams zolang je lokaal werkt.",
            "<b>Werk per ronde op één plek</b>: lokaal óf in Teams, niet door elkaar. Anders raken de twee "
            "mappen uit elkaar.",
            "<b>Nieuwe versie?</b> Kopieer de nieuwe exe opnieuw uit " + code(TOOLS) + ". Je oude exe "
            "werkt niet automatisch bij.",
        ]),
        ("h2", "Na een ronde: terugzetten naar Teams"),
        ("p", "Kopieer na het opladen in STEP de nieuwe bestanden terug naar je persoonsmap in Teams, zodat "
              "het archief daar compleet blijft:"),
        ("bullets", [
            "de inhoud van " + code("5_Uploaded") + " (het archief van wat al opgeladen is);",
            "de nieuwe documenten uit " + code("PDF") + ", in dezelfde type- en taalmappen;",
            "het rapport " + code("SAP_code_report_<datum>.xlsx") + " uit je " + code("Images") + "-map;",
            "de zips uit " + code(r"3_ZIP_uploads_STEP\DONE") + ", als je team die bijhoudt.",
        ]),
        ("tip", "Tip", "Kies bij het terugkopiëren voor <b>Bestanden overslaan</b> als Windows vraagt of het "
                       "bestaande bestanden moet vervangen. Zo overschrijf je niets wat al in Teams staat."),

        ("h1", "6  Stap voor stap: één ronde"),
        ("h2", "Stap 1 · Kies je map"),
        ("p", "Klik op <b>Browse…</b> en kies je persoonsmap. Dit hoeft maar één keer: de tool onthoudt hem. "
              "<b>Open folder</b> opent je " + code("Images") + "-map in de Verkenner."),

        ("h2", "Stap 2 · Download & rename"),
        ("p", "Gebruik deze stap voor afbeeldingen die nog geen SAP-naam hebben. Hebben je afbeeldingen al "
              "een SAP-naam, zet ze dan rechtstreeks in " + code("2_Image_Downloads") + " en ga naar stap 3."),
        ("steps", [
            "Klik op <b>Open list</b>. De tool maakt " + code(LIST) + " in " + code("0_Supplier_Downloads")
            + " (als die er nog niet is) en opent hem in Excel.",
            "Vul het tabblad <b>Images</b> in: één rij per afbeelding. Hoe dat werkt, staat in hoofdstuk 7; "
            "voor varianten in hoofdstuk 8.",
            "Gebruik je bestanden van de leverancier in plaats van links? Klik op <b>Open supplier folder</b> "
            "en zet ze in " + code("0_Supplier_Downloads") + ".",
            "<b>Sla de lijst op en sluit hem in Excel.</b>",
            "Klik op <b>Download & rename</b>. Elke afbeelding komt met haar SAP-naam in "
            + code("2_Image_Downloads") + ". In de kolom <b>Result</b> staat per rij wat er gebeurd is, en "
            "de titel van stap 2 wordt groen of oranje.",
            "Is de ronde klaar? Sluit de lijst en klik op <b>Archive list</b>: de tool bewaart een kopie met "
            "de resultaten in " + code(r"0_Supplier_Downloads\Lists") + " en maakt de lijst leeg voor de "
            "volgende ronde.",
        ]),
        ("h2", "Wat de tool in stap 2 voor je regelt"),
        ("bullets", [
            "<b>De naam.</b> Uit de SAP-code en het Image number: 0 → " + code("14731396") + ", 1 → "
            + code("14731396_d1") + ", 2 → " + code("14731396_d2") + ".",
            "<b>De juiste extensie.</b> De tool kijkt in het bestand zelf. Een PNG blijft " + code(".png")
            + ", een Photoshop-bestand " + code(".psd") + ", wat de link of de lijst ook zegt. Zo zet stap 3 "
            "het correct om, met een witte achtergrond.",
            "<b>Varianten.</b> SAP-codes met dezelfde PG ID krijgen automatisch dezelfde beelden "
            "(hoofdstuk 8).",
            "<b>De grootste versie.</b> Links met " + code("/media/catalog/product/cache/…") + " geven bij "
            "veel webshops een verkleinde kopie. De tool haalt automatisch het origineel op, bijvoorbeeld "
            "1500 × 1000 px in plaats van 870 × 580 px.",
            "<b>Websites die automatische downloads weigeren</b> (bv. ansell.com, HTTP 403). De tool probeert "
            "het dan opnieuw via Windows zelf, zoals de oude macro deed. Tussen twee downloads van dezelfde "
            "website wacht de tool 2 seconden: wie veel bestanden snel na elkaar vraagt, wordt soms een tijd "
            "geblokkeerd. Weigert een website drie keer na elkaar, dan probeert de tool de rest van die "
            "website niet meer.",
            "<b>Links met een vraagteken</b> (" + code("…PNG?nocache=175…") + ") mag je gewoon volledig "
            "plakken.",
            "<b>Geen afbeelding, geen bestand.</b> Geeft een link een foutpagina, een onderhoudspagina of een "
            "PDF terug, dan zet de tool niets in " + code("2_Image_Downloads") + ".",
            "<b>Elke link maar één keer.</b> Staat dezelfde link op 30 rijen, dan wordt hij één keer "
            "gedownload.",
            "<b>Niets wordt overschreven.</b> Staat een SAP-naam al in " + code("2_Image_Downloads")
            + ", dan wordt de rij overgeslagen.",
            "Leveranciersbestanden waarvoor alle rijen gelukt zijn, gaan naar "
            + code(r"0_Supplier_Downloads\DONE") + ".",
        ]),

        ("h2", "Stap 3 · Convert images"),
        ("p", "Klik op <b>Convert images</b>. De tool leest .png, .webp, .avif, .tif/.tiff, .gif, .bmp, "
              ".heic/.heif, .psd (Photoshop) en .jpg. Alles wordt een .jpg met witte achtergrond in "
              + code("1_Converted_images") + ". De originelen gaan als back-up naar "
              + code("4_Converted_Done") + ", en er wordt een Excel-rapport gemaakt. Klik op "
              "<b>Open report</b> om het te bekijken."),
        ("bullets", [
            "<b>Te groot wordt verkleind.</b> Is de langste kant groter dan 3000 px, dan wordt het beeld "
            "verkleind tot 3000 px, met behoud van de verhoudingen. Een PSD van 2132 × 5000 wordt 1279 × 3000. "
            "Het origineel op ware grootte staat in " + code("4_Converted_Done") + ".",
            "<b>Varianten</b> krijgen hier hun .jpg: de tool kopieert het geconverteerde beeld naar elke "
            "SAP-code van de PG ID.",
            "<b>Photoshop-bestanden</b>: de tool gebruikt het samengevoegde beeld dat Photoshop in het bestand "
            "bewaart. Een 16-bit PSD kan niet gelezen worden en blijft in " + code("2_Image_Downloads") + ".",
            "<b>Keep originals in 2_Image_Downloads</b>: converteren, maar de originelen laten staan.",
            "Van een geanimeerde GIF of een TIFF met meerdere pagina's wordt alleen het eerste beeld gebruikt.",
            "Bestaan er twee versies van dezelfde naam (bv. " + code("123.jpg") + " en " + code("123.png")
            + "), dan wint de .jpg en wordt de andere overgeslagen.",
            "Er wordt geen back-up-zip meer gemaakt. Oude " + code("Images_backup_….zip") + "-bestanden mag "
            "je verwijderen.",
        ]),

        ("img", "De meldingen na Convert images: per beeld wat de Asset Guidelines opmerken.", "shots/messages.png", 150),
        ("img", "Alleen meldingen over de Asset Guidelines: een infovenster, geen waarschuwing.", "shots/convert_info.png", 105),
        ("h2", "Stap 4 · Make zip files"),
        ("p", "Klik op <b>Make zip files</b>. De .jpg's worden gebundeld in zips van maximaal 400 in "
              + code("3_ZIP_uploads_STEP") + " en verhuizen naar het archief " + code("5_Uploaded")
              + ". Klik op <b>Open zip folder</b> en laad de zips op in STEP. Achteraan de naam staan de datum "
              "en het uur, bv. " + code("Converted_images_Jan_Peeters_part1_of_1_2026-12-02_143005.zip")
              + ", zodat een nieuwe zip nooit een oudere overschrijft, ook niet in " + code("DONE")
              + ". Met <b>Delete old zip files "
              "first</b> verwijder je eerst zips van een vorige ronde die nog in de map staan."),

        ("h2", "Stap 5 · After uploading to STEP"),
        ("p", "Elke zip die nog wacht, heeft een vinkje. Vink de zips aan die je in STEP hebt opgeladen "
              "(of klik op <b>Tick all</b>) en klik op <b>Move ticked zips to DONE</b>. Ze gaan naar "
              + code(r"3_ZIP_uploads_STEP\DONE") + ", zodat alleen de zips blijven staan die nog moeten. "
              "Je mag de delen van één ronde op verschillende momenten afvinken."),

        ("img", "Stap 5: de beeldenzip is aangevinkt; de PDF-zip wacht nog.", "shots/step5.png", 150),
        ("h2", "Opruimen · Clean up"),
        ("p", "De back-up- en DONE-mappen worden nooit vanzelf leeggemaakt en worden dus steeds groter. "
              "Vind jij dat ze leeg mogen, om plaats te maken op SharePoint of op je computer? Vink ze dan "
              "aan onder <b>Clean up</b>, onderaan het venster. Beelden en PDF's ruim je apart op: klik op "
              "<b>Empty ticked image folders</b> of <b>Empty ticked PDF folders</b>. Een knop maakt alleen de "
              "aangevinkte mappen van zijn eigen groep leeg. Bij elke map zie je hoeveel bestanden erin zitten "
              "en hoeveel plaats ze innemen."),
        ("table", [["Groep", "Map", "Wat zit erin?"],
                   ["Images", code("4_Converted_Done"), "De originelen na het converteren."],
                   ["Images", code("5_Uploaded"), "Het archief van de gezipte beelden. Het rapport telt de "
                    "eerder opgeladen beelden daarna opnieuw vanaf nul."],
                   ["Images", code(r"3_ZIP_uploads_STEP\DONE"), "Opgeladen zips met beelden."],
                   ["Images", code(r"0_Supplier_Downloads\DONE"), "Alleen de beelden van de leverancier "
                    "die al gebruikt zijn."],
                   ["PDF", code(r"PDF\…\DONE"), "De DONE-mappen in elke taalmap onder PDF."],
                   ["PDF", code(r"PDF\ZIP\DONE"), "Opgeladen zips met PDF's."],
                   ["PDF", code(r"0_Supplier_Downloads\DONE"), "Alleen de PDF's van de leverancier die al "
                    "gebruikt zijn."]], [18, 56, 96]),
        ("warn", "Let op", "De tool vraagt eerst of je zeker bent. Alles in de aangevinkte mappen wordt "
                           "definitief verwijderd, niet naar de prullenbak van je computer. De mappen zelf "
                           "blijven. In een Teams-map houdt de prullenbak van SharePoint de bestanden nog "
                           "een tijd bij."),

        ("img", "Clean up met twee mappen aangevinkt. Bij elke map staat hoeveel bestanden en plaats.", "shots/cleanup.png", 150),
        ("img", "De vraag voor er iets verwijderd wordt.", "shots/cleanup_confirm.png", 105),
        ("h1", "7  Werken met de Excel-lijst"),
        ("p", "Alles wat de tool in stap 2 moet doen, staat in één Excel-bestand: " + code(LIST) + " in "
              + code("0_Supplier_Downloads") + ". Klik op <b>Open list</b> om het te openen; bestaat het nog "
              "niet, dan maakt de tool het aan. Het heeft drie tabbladen, soms vier:"),
        ("table", [["Tabblad", "Waarvoor?"],
                   ["Images", "De afbeeldingen: één rij per afbeelding. Wordt gebruikt door <b>Download & "
                    "rename</b>."],
                   ["PDF", "De documenten: één rij per document. Wordt gebruikt door <b>Download PDFs</b> "
                    "(hoofdstuk 9)."],
                   ["How to", "Uitleg en voorbeelden, ook in het Engels. De tool leest dit tabblad niet."],
                   ["Refused links", "Alleen als een website downloads weigerde: per afbeelding de link en "
                    "de naam waaronder je ze zelf opslaat (hoofdstuk 11). Verdwijnt vanzelf als alles gelukt is."]],
         [30, 140]),
        ("h2", "Het tabblad Images"),
        ("table", [["Kolom", "Wat vul je in?"],
                   ["SAP Code", "De SAP-code van het product, bv. " + code("14731396") + "."],
                   ["PG ID", "Alleen voor varianten: de productgroep uit STEP, bv. " + code("PG_23029680")
                    + ". Leeg voor een product zonder varianten (hoofdstuk 8)."],
                   ["Image number", code("0") + " of leeg voor de hoofdafbeelding, " + code("1") + ", "
                    + code("2") + ", " + code("3") + " … voor de detailafbeeldingen."],
                   ["Source", "Een link (" + code("https://…") + ") of een leveranciersbestandsnaam. Het "
                    "bestand staat in " + code("0_Supplier_Downloads") + " of al in "
                    + code("2_Image_Downloads") + "; het krijgt zijn SAP-naam."],
                   ["New name", "Laat leeg: de naam komt uit SAP Code en Image number en de tool vult hem "
                    "zelf in. Typ hem alleen voor een afwijkende naam, bv. " + code("14731396_d1")
                    + " of kortweg " + code("_d1") + ". Ingevuld heeft hij voorrang."],
                   ["Result", "Vult de tool in. Laat leeg."]], [30, 140]),
        ("sheet", images_simple(["OK (original instead of cache)", "OK",
                                    "Failed: not an image"]), IMAGES_W,
         "Voorbeeld van het tabblad Images na <b>Download & rename</b>. De tool maakt "
           + code("13169385_d1") + ", " + code("14731396") + ", " + code("14731385") + " en "
           + code("17974475_d2") + "; de laatste link gaf geen afbeelding terug.",
           ["ok", "ok", "ok", "ok", "fail"]),
        ("img", "Het tabblad Images in Excel na Download & rename, met de kolom Result.", "shots/excel_images.png", 165),
        ("h2", "Welke naam krijgt een afbeelding?"),
        ("table", [["SAP Code", "Image number", "New name", "Naam van het bestand"],
                   ["14731396", "0 of leeg", "", code("14731396.png")],
                   ["14731396", "1", "", code("14731396_d1.png")],
                   ["14731396", "3", "", code("14731396_d3.psd")],
                   ["14731396", "", code("_d2"), code("14731396_d2.jpg")],
                   ["", "", code("13169385_d1.jpg"), code("13169385_d1.webp") + " (als het een WebP is)"]],
         [30, 30, 40, 70]),
        ("p", "De extensie komt altijd uit het bestand zelf, nooit uit de lijst. Een formule in New name, zoals "
              "in de oude macro, heb je niet meer nodig."),
        ("h2", "Tips voor Excel"),
        ("bullets", [
            "<b>Plak uit STEP als waarden.</b> Kopieer de kolommen SAP Code en PG ID uit je STEP-export en plak "
            "ze in kolom A en B met <b>Ctrl+Shift+V</b> (Plakken als waarden). Zo neem je geen opmaak of "
            "formules over.",
            "<b>Geen fill down nodig.</b> Je hoeft URL's niet zelf naar beneden te kopiëren voor varianten: de "
            "tool doet dat (hoofdstuk 8). Wil je toch één link op meerdere rijen, dan mag dat ook.",
            "<b>Laat de koprij staan.</b> De tool zoekt de kolommen op hun naam in rij 1. Je mag kolommen "
            "verplaatsen of er eigen kolommen bij zetten (bv. een opmerking), zolang de kopnamen blijven.",
            "<b>Typ niet in Result.</b> Die kolom wordt bij elke run overschreven.",
            "<b>Sla op en sluit Excel voor je klikt.</b> In een Teams-map vergrendelt Excel het bestand "
            "volledig; de tool kan het dan niet lezen. Je krijgt dan een melding, en er is niets veranderd.",
            "<b>Opent iemand de lijst terwijl de tool bezig is</b>, dan komen de resultaten in een kopie "
            + code("Rename_list_result_<datum>.xlsx") + " ernaast. De afbeeldingen zijn wel geplaatst.",
            "<b>Opnieuw draaien mag.</b> Rijen die al gelukt zijn, worden overgeslagen (geel). Alleen wat "
            "mislukt was, wordt opnieuw geprobeerd.",
            "<b>Beelden die al geconverteerd of gezipt zijn</b> (in " + code("1_Converted_images") + " of "
            + code("5_Uploaded") + ") en PDF's die al in " + code("DONE") + " staan, worden ook overgeslagen. "
            "Wil je zo'n beeld toch vervangen, verwijder dan eerst de .jpg daar.",
            "<b>Na een ronde:</b> sluit de lijst en klik op <b>Archive list</b>. Een kopie met de kolom "
            "Result gaat naar " + code(r"0_Supplier_Downloads\Lists") + " (bv. "
            + code("Rename_list_2026-10-22_1430.xlsx") + "), en de tabbladen Images en PDF zijn weer leeg, "
            "met hun keuzelijsten. Zo zie je later nog welk leveranciersbestand bij welke SAP-code hoorde.",
        ]),
        ("table", [["Kleur in Result", "Betekenis"],
                   ["<font color='#2e7d32'><b>Groen</b></font>  OK", "Geplaatst. Tussen haakjes staat soms extra "
                    "uitleg, bv. " + code("OK (is PNG, so 14731396.png)") + "."],
                   ["<font color='#a68a00'><b>Geel</b></font>  Skipped", "Overgeslagen: staat er al, of is een "
                    "herhaalde rij."],
                   ["<font color='#a63a00'><b>Rood</b></font>  Failed", "Mislukt; de tekst zegt waarom "
                    "(hoofdstuk 11)."]], [40, 130]),
        ("tip", "Een lijst van een oudere versie?",
         "Die wordt vanzelf bijgewerkt zodra je <b>Open list</b> of een downloadknop gebruikt (met de lijst "
         "gesloten in Excel): het tabblad 'List' heet voortaan 'Images', de kolommen SAP Code, PG ID en Image "
         "number komen vooraan, en het tabblad PDF komt erbij. Je rijen blijven staan."),

        ("h1", "8  Varianten met een PG ID"),
        ("p", "Varianten van één product, zoals maten of kleuren, hebben in STEP elk hun eigen SAP-code, maar "
              "dezelfde PG ID. Ze delen hun afbeeldingen en documenten. Je vult die maar één keer in."),
        ("steps", [
            "Plak uit je STEP-export de kolommen SAP Code en PG ID in kolom A en B van het tabblad Images.",
            "Kies per PG ID <b>één</b> SAP-code en vul voor die SAP-code de afbeeldingen in: één rij per "
            "afbeelding, met Image number en Source.",
            "Zet daaronder de andere SAP-codes van die PG ID en laat hun <b>Source leeg</b>. Zoals een fill "
            "down in Excel: een variant neemt de rijen met een Source die er direct boven staan.",
            "Klik op <b>Download & rename</b>. Elke SAP-code zonder Source krijgt alle afbeeldingen van zijn "
            "PG ID, onder zijn eigen naam.",
        ]),
        ("sheet", images_variants(
            "OK (from 20570139, PG_23029680; copied after conversion)",
            "Failed: no Source, and no row of PG_25380301 has one"), IMAGES_W,
            "Drie afbeeldingen voor 20570139; de varianten 20570128 en 20570117 krijgen ze automatisch. "
            "7304303 heeft geen PG ID en werkt zoals gewoon. PG_25380301 heeft geen enkele rij met een Source.",
         ["ok", "ok", "ok", "ok", "ok", "ok", "fail"]),
        ("table", [["SAP Code", "Krijgt"],
                   ["20570139", code("20570139") + ", " + code("_d1") + ", " + code("_d2") + " (gedownload)"],
                   ["20570128", code("20570128") + ", " + code("_d1") + ", " + code("_d2") + " (overgenomen)"],
                   ["20570117", code("20570117") + ", " + code("_d1") + ", " + code("_d2") + " (overgenomen)"]],
         [30, 140]),
        ("h2", "Hoe de tool dat slim aanpakt"),
        ("bullets", [
            "Elke link wordt maar één keer gedownload, hoeveel varianten er ook zijn.",
            "Alleen de originelen komen in " + code("2_Image_Downloads") + ". Een PSD van 45 MB voor 30 "
            "varianten zou anders 1,3 GB zijn. De statusregel toont de varianten apart: "
            + code("To convert: 4 (+132 variants)") + ".",
            "Bij <b>Convert images</b> wordt elk origineel één keer omgezet, en daarna wordt de .jpg naar elke "
            "variant gekopieerd in " + code("1_Converted_images") + ".",
            "Tot dan onthoudt de tool welke variant welk beeld krijgt in " + code(r"0_Supplier_Downloads\variants_pending.json")
            + ". Dat bestand verdwijnt vanzelf na de conversie. <b>Verwijder het niet</b> zolang er varianten "
            "wachten.",
            "Een rij die zelf een Source heeft, krijgt alleen die afbeelding; de tool vult hem niet aan.",
            "Hebben twee SAP-codes van dezelfde PG ID elk een hoofdafbeelding, dan krijgen de lege varianten "
            "die van de eerste rij.",
        ]),
        ("warn", "Let op", "Alleen namen die met een SAP-code beginnen, kunnen naar varianten gaan. Gebruik dus "
                           "SAP Code met Image number (of " + code("_d1") + " in New name), geen eigen naam."),

        ("h1", "9  Documenten (PDF)"),
        ("p", "Veiligheidsfiches, technische fiches en andere leveranciersdocumenten gaan via het tabblad "
              "<b>PDF</b> van dezelfde lijst. Dat vervangt het tabblad 'Create DOC name' van Supplier "
              "downloader.xlsm. De documenten worden niet geconverteerd of gezipt: ze komen hernoemd in de "
              "juiste map, klaar om in STEP op te laden."),
        ("steps", [
            "Klik op <b>Open list</b> en ga naar het tabblad <b>PDF</b>.",
            "Vul per document een rij in (zie hieronder). Type en Language kies je uit een keuzelijst.",
            "Sla de lijst op en sluit hem in Excel.",
            "Kies onder de knoppen <b>STEP upload</b> of <b>RPA transfer</b> (zie 'STEP of RPA' hieronder).",
            "Klik op <b>Download PDFs</b> (de tweede rij knoppen in stap 2).",
            "Klik op <b>Open PDF folder</b>: elk document staat in de map van zijn type en taal.",
        ]),
        ("table", [["Kolom", "Wat vul je in?"],
                   ["SAP Code, PG ID", "Zoals op het tabblad Images, met dezelfde automatische aanvulling voor "
                    "varianten: een rij met SAP Code en PG ID maar zonder URL krijgt de documenten van de rijen van "
                    "die PG ID direct erboven."],
                   ["Type", "De documentcode, uit de keuzelijst (tabel hieronder)."],
                   ["Language", code("ENBX") + ", " + code("FRBX") + " of " + code("NLBX") + ", uit de "
                    "keuzelijst."],
                   ["Year, Month, Day", "De uploaddatum, bv. " + code("2026") + " " + code("10") + " "
                    + code("21") + ". Maand en dag krijgen altijd twee cijfers in de naam."],
                   ["URL", "De link naar de PDF, of de naam van een PDF in " + code("0_Supplier_Downloads") + "."],
                   ["DOC name", "Toont de naam die het bestand krijgt. Typ er niet in."],
                   ["Result", "Vult de tool in, met de map waarin het document kwam."]], [34, 136]),
        ("sheet", pdf_example("OK (…; from 17206778, PG_15155679)"), PDF_W,
            "Voorbeeld van het tabblad PDF. De variant 17206767 krijgt de technische fiche van PG_15155679 "
            "als " + code("TS_ENBX_17206767_2026-10-21.pdf") + ".",
         ["ok", "ok", "ok"]),
        ("img", "Het tabblad PDF in Excel na Download PDFs. DOC name toont de naam van elk document.", "shots/excel_pdf.png", 165),
        ("p", "Hetzelfde document in meerdere talen? Maak per taal een blok: één rij met de URL en daaronder "
              "de varianten. Elke variant krijgt het document van zijn eigen blok."),
        ("sheet", pdf_blocks(), PDF_W,
         "Een blok NL en een blok FR. 20570128 en 20570117 krijgen elk één NL- en één FR-fiche.",
         ["ok"] * 6),
        ("h2", "De naam en de map"),
        ("p", "Elk document krijgt " + code("TYPE_TAAL_SAPCODE_JJJJ-MM-DD.pdf") + " en komt in "
              + code(r"Assets_downloads\PDF\<map van het type>\<EN, FR of NL>") + ". " + code("NLBX")
              + " gaat naar " + code("NL") + ", " + code("FRBX") + " naar " + code("FR") + ", "
              + code("ENBX") + " naar " + code("EN") + "."),
        ("table", [["Code", "Document", "Map in PDF"]] + [[code(c), d, f] for c, d, f in DOC_TYPES],
         [18, 76, 76]),
        ("bullets", [
            "Wat geen echte PDF is (bv. een foutpagina), wordt geweigerd: " + code("Failed: not a PDF") + ".",
            "Een document met dezelfde naam in die map wordt niet overschreven, maar overgeslagen.",
            "Een datum die niet bestaat (30 februari) of een SAP-code met letters geeft een duidelijke melding "
            "in Result.",
            "Download PDFs verandert de kleur van stap 2 niet: die gaat over de afbeeldingen.",
            "Elke taalmap krijgt een lege map " + code("DONE") + ", voor de documenten die je al hebt "
            "opgeladen of verplaatst.",
        ]),
        ("img", "De map PDF\\Technical Sheet\\NL: de documenten met hun STEP-naam en de map DONE.", "shots/explorer_pdf.png", 125),
        ("h2", "STEP of RPA"),
        ("p", "Onder de PDF-knoppen kies je waarvoor de namen dienen. De tool onthoudt je keuze."),
        ("table", [["Keuze", "Naam", "Wanneer?"],
                   ["STEP upload", code("SDS_NLBX_14731396_2026-10-21.pdf"), "Je laadt de documenten zelf op "
                    "in STEP."],
                   ["RPA transfer", code("14731396.pdf"), "Je sleept de documenten naar de SharePoint-map van "
                    "de robot. Type en taal staan al in de mapnaam."]], [30, 66, 74]),
        ("bullets", [
            "Bij RPA transfer krijgen ook de documenten die al met hun volledige STEP-naam in de PDF-map "
            "staan, hun SAP-code als naam. Documenten in " + code("DONE") + " blijven zoals ze zijn.",
            "Staat er al een document met die SAP-code in de map, dan wordt niets overschreven: de tool meldt "
            "het in de berichten.",
        ]),
        ("img", "Stap 2 met de knoppen voor de PDF's en de keuze STEP upload of RPA transfer.", "shots/step2.png", 150),
        ("h2", "PDF's zippen voor STEP"),
        ("p", "Wil je de documenten met STEP-naam in één keer importeren in STEP, gebruik dan zips. Dit kan "
              "alleen met <b>STEP upload</b>: bij RPA transfer is de knop grijs."),
        ("steps", [
            "Klik op <b>Make PDF zips</b>. De tool loopt de hele PDF-map af en steekt elk document met "
            "STEP-naam dat nog niet in " + code("DONE") + " staat in zips van maximaal 400, in "
            + code(r"PDF\ZIP") + ".",
            "Elk gezipt document gaat naar de map " + code("DONE") + " ernaast, bv. "
            + code(r"PDF\Safety Data Sheet\NL\DONE") + ". Een ouder bestand met dezelfde naam daar wordt "
            "vervangen.",
            "Laad de zips op in STEP.",
            "Vink ze aan in stap 5 en klik op <b>Move ticked zips to DONE</b>: ze gaan naar "
            + code(r"PDF\ZIP\DONE") + ".",
        ]),
        ("p", "Documenten zonder STEP-naam (bv. " + code("14731396.pdf") + ") gaan niet mee in de zip en "
              "blijven staan; de berichten tonen welke."),

        ("img", "De map PDF\\ZIP na Make PDF zips, met de map DONE voor opgeladen zips.", "shots/explorer_zip.png", 125),
        ("h1", "10  Het rapport en de Asset Guidelines"),
        ("p", "Na stap 3 staat er een rapport " + code("SAP_code_report_<datum_tijd>.xlsx") + " in je "
              + code("Images") + "-map. Het gaat over de huidige ronde, varianten inbegrepen."),
        ("table", [["Tabblad", "Wat staat erin?"],
                   ["Overview", "Samenvatting van de ronde, het totaal in 5_Uploaded en het aantal problemen."],
                   ["Warnings", "Elk probleem van de ronde: één rij per bestand, één kolom per controle, "
                    "en ontbrekende afbeeldingen per SAP-code."],
                   ["Matrix", "Per SAP-code welke afbeeldingen er zijn (hoofdafbeelding, _d1, _d2 …). "
                    "Zo zie je meteen welke ontbreekt."],
                   ["Guidelines", "Per afbeelding: grootte, dpi, kleur, hoeveel van het beeld het product vult."],
                   ["SAP codes", "De lijst unieke SAP-codes, klaar om te kopiëren."],
                   ["Files", "Alle bestandsnamen met hun SAP-code en variant."]], [32, 138]),
        ("p", "Elke afbeelding wordt gecontroleerd tegen de Lyreco Asset Guidelines. Dat zijn <b>meldingen ter "
              "info</b>, geen blokkering: de beelden worden gewoon geconverteerd en gezipt. Jij beslist of je "
              "een beter beeld zoekt."),
        ("table", [["Regel", "Wat doet de tool?"],
                   ["Maximaal 3000 px aan de langste zijde", "<b>Past hij aan:</b> groter wordt bij het "
                    "converteren verkleind tot 3000 px."],
                   ["Minimaal 1500 px aan de langste zijde", "Meldt het. Vergroten maakt een beeld niet scherper."],
                   ["Minstens 300 dpi", "Meldt het, alleen als het bestand een dpi bevat (anders \"unknown\"). "
                    "Meer dan 300 is goed."],
                   ["Het product vult minstens 90% van het beeld", "Meldt het. Op een niet-witte achtergrond: "
                    "\"check by eye\"."],
                   ["Een echte JPEG", "Zorgt ervoor bij het converteren; meldt een vals .jpg-bestand."],
                   ["Naam " + code("123456.jpg") + " of " + code("123456_d1.jpg"), "Meldt een andere naam."]],
         [62, 108]),
        ("img", "Het tabblad Warnings van het rapport: per beeld de meldingen, ter info.", "shots/excel_warnings.png", 165),
        ("tip", "Te klein?", "Ook het origineel van een leverancier kan kleiner zijn dan 1500 px. "
                             "Vraag dan een grotere afbeelding aan de leverancier of zoek een andere bron."),

        ("h1", "11  Problemen oplossen"),
        ("table", [["Melding", "Wat doe je?"],
                   ["Rename_list.xlsx is open in Excel", "Sla de lijst op, sluit hem in Excel en klik opnieuw. "
                    "Er is niets veranderd."],
                   ["…the results are in Rename_list_result_….xlsx", "De lijst werd geopend terwijl de tool bezig "
                    "was. De bestanden zijn wel geplaatst; de resultaten staan in die kopie."],
                   ["Not found in 0_Supplier_Downloads or 2_Image_Downloads", "Het bestand staat in geen van "
                    "beide mappen, of de naam is anders gespeld. Hoofdletters en de extensie maken niet uit."],
                   ["Download failed: HTTP 404", "De link bestaat niet (meer). Kopieer de link opnieuw van de "
                    "website van de leverancier."],
                   ["Check the language: same file as FRBX", "De PDF is hetzelfde bestand als die in de andere "
                    "taal. Sommige websites kiezen zelf de taal, wat de link ook zegt. Open de PDF en kijk de "
                    "taal na. Is ze fout: wis de PDF, download hem met de hand in 0_Supplier_Downloads en zet zijn "
                    "naam in URL."],
                   ["Download failed: HTTP 403", "De website weigert de download, ook via Windows. De tool zet "
                    "de geweigerde links dan in Rename_list.xlsx › tabblad Refused links, met de naam "
                    "waaronder je elke afbeelding opslaat. Open de links één voor één, sla elke afbeelding op "
                    "in 0_Supplier_Downloads met die naam, en klik opnieuw op Download & rename. De lijst "
                    "hoef je verder niet aan te passen."],
                   ["Download failed: the website blocks downloads for now; try again later",
                    "De website heeft de downloads tijdelijk geblokkeerd, meestal een paar uur. Open later één "
                    "link in je browser: toont die de afbeelding weer, klik dan opnieuw op Download & rename. "
                    "Wat al gelukt is, wordt overgeslagen."],
                   ["Download failed: website not found", "Typfout in de link, of geen internet."],
                   ["Failed: path too long for Windows; give the file a shorter name",
                    "De bestandsnaam is te lang voor Windows (in een diepe Teams-map meer dan ±95 tekens). "
                    "Geef het bestand een kortere naam en zet die naam in Source."],
                   ["Failed: not an image", "De link geeft geen afbeelding, maar bv. een webpagina of een PDF. "
                    "Open de link in je browser en kopieer het adres van de afbeelding zelf (rechtermuisklik → "
                    "Afbeeldingsadres kopiëren). Ligt de website van de leverancier tijdelijk plat, probeer dan "
                    "later opnieuw: gelukte rijen worden overgeslagen."],
                   ["Failed: not a PDF", "Zoals hierboven, maar voor het tabblad PDF."],
                   ["Failed: no Source, and no row of PG_… has one", "Geen enkele rij van die PG ID heeft een "
                    "Source. Vul de afbeeldingen in voor één SAP-code van die PG ID."],
                   ["Failed: no name: fill in SAP Code …", "De rij heeft geen SAP Code en geen New name, of het "
                    "Image number is geen getal."],
                   ["Type must be one of … / Language must be one of …", "Kies Type en Language uit de "
                    "keuzelijst."],
                   ["SAP must be a number / … is not a date", "Controleer SAP Code, Year, Month en Day."],
                   ["Skipped: … already exists", "Die naam bestaat al. Wil je hem vervangen, verwijder dan eerst "
                    "het oude bestand."],
                   ["Failed: … already comes from …", "Twee verschillende bronnen krijgen dezelfde naam. "
                    "Pas een van de twee aan."],
                   ["NOTE: … variant(s) wait for a picture …", "Het beeld van die varianten is nog niet "
                    "geconverteerd (bv. omdat de conversie mislukte). Na een geslaagde conversie krijgen ze het."],
                   ["\"Windows protected your PC\"", "More info → Run anyway. Mag dat niet, vraag het aan IT."],
                   ["De tool opent de verkeerde map", "Klik op Browse… en kies de juiste persoonsmap."],
                   ["Een bestand kan niet geconverteerd worden", "Het blijft in 2_Image_Downloads staan. "
                    "De meldingen onderaan het venster zeggen waarom (bv. een 16-bit PSD)."]], [62, 108]),

        ("h1", "12  Goed om te weten"),
        ("bullets", [
            "De tool werkt alleen in de map die jij kiest. Hij raakt nooit bestanden van anderen aan.",
            "Niets wordt verwijderd zonder back-up: originelen gaan naar " + code("4_Converted_Done")
            + ". Er wordt geen back-up-zip meer gemaakt.",
            "Alle meldingen verschijnen onderaan het venster, in het vak <b>Messages</b>. Rood is een fout, "
            "oranje een waarschuwing.",
            "De tool onthoudt je laatst gebruikte map in je eigen Windows-profiel, niet naast het programma. "
            "Iedereen kan dus dezelfde exe uit " + code("___TOOLS") + " gebruiken.",
            "Grote Photoshop-bestanden downloaden duurt langer dan JPG's; het venster blijft wel bruikbaar.",
        ]),
    ],
}

# ─────────────────────────────────────────────────────────────── English
EN = {
    "doc_title": "User manual Assets Converter for STEP",
    "subtitle": "Getting product images and documents ready for STEP, "
                "from supplier link to zip file",
    "footer": "Lyreco Benelux · Product Content · User manual Assets Converter for STEP",
    "toc_head": "Contents",
    "toc": ["What does the tool do?", "What do you need?", "Your folders", "Starting for the first time",
            "Working on your own hard drive (recommended)", "Step by step: one round",
            "Working with the Excel list", "Variants with a PG ID", "Documents (PDF)",
            "The report and the Asset Guidelines", "Troubleshooting", "Good to know"],
    "body": [
        ("h1", "1  What does the tool do?"),
        ("p", "Assets Converter for STEP is a small Windows program that gets product images and supplier "
              "documents ready for STEP. It needs no Python and no installation: it is one file you "
              "double-click. You work through the steps from top to bottom:"),
        ("table", [["Step", "What happens?"],
                   ["1  Choose your folder", "You pick your own person folder. The tool remembers it for "
                    "next time."],
                   ["2  Download & rename", "You fill in one Excel list. The tool fetches the images (from a link "
                    "or as a file), gives them their SAP name and puts them in " + code("2_Image_Downloads")
                    + ". Variants with the same PG ID get the same images automatically. <b>Download PDFs</b> "
                    "does the same for documents."],
                   ["3  Convert images", "Everything becomes a .jpg with a white background, scaled down to at "
                    "most 3000 px, checked against the Lyreco Asset Guidelines, with an Excel report."],
                   ["4  Make zip files", "The images are bundled into zip files of at most 400."],
                   ["5  After uploading", "Tick the zips you have uploaded to STEP. They move to "
                    + code("DONE") + "."]], [42, 128]),
        ("img", "The Assets Converter showing steps 1 to 3 and the messages at the bottom. Steps 4, 5 and Clean up are "
                "below them; scroll down with the mouse wheel or the scroll bar."),
        ("h2", "What do the colours mean?"),
        ("table", [["Step title", "Meaning"],
                   ["<font color='#2d2e87'><b>Blue</b></font>", "Still to do in this round."],
                   ["<font color='#2e7d32'><b>Green with a tick</b></font>", "Done."],
                   ["<font color='#a63a00'><b>Orange with a count, e.g. 84/87</b></font>",
                    "Partly done: 84 of the 87 rows or files. You can carry on; the rest is in the messages and "
                    "in the Result column."]], [62, 108]),
        ("p", "Running a step again turns the steps after it blue again: you start a new round. Step 5 only "
              "turns green once every zip has been moved to DONE."),
        ("p", "Step 2 replaces the Excel macros <b>RENAME.xlsm</b> and <b>Supplier downloader.xlsm</b>, "
              "including its 'Create IMG name' and 'Create DOC name' sheets. No more copying folder paths or "
              "dragging formulas: the tool knows your folder and makes the names itself."),

        ("h1", "2  What do you need?"),
        ("bullets", [
            f"<b>The program</b>: {code(EXE)} in {code(TOOLS)}, together with this manual and the quick "
            "guide. Always use the highest version number.",
            "<b>Your person folder</b> in PRODUCT CONTENT, for example " + code(r"PRODUCT CONTENT\Jan Peeters")
            + ", containing " + code(r"Assets_downloads\Images") + " and " + code(r"Assets_downloads\PDF") + ".",
            "<b>Excel</b>, for the list in step 2 and the report in step 3.",
            "<b>An export from STEP</b> with the columns SAP Code and PG ID, if you work with variants.",
            "<b>Internet</b>, only for downloading from links in step 2. Everything else works offline.",
        ]),

        ("h1", "3  Your folders"),
        ("p", "Everyone has the same folders in " + code(r"<your name>\Assets_downloads") + ". If a folder is "
              "missing, the tool creates it."),
        ("tree", [(0, r"Jan Peeters\Assets_downloads"), (1, "Images"),
                  (2, "0_Supplier_Downloads      Rename_list.xlsx and supplier files"),
                  (3, "DONE                    processed supplier files"),
                  (2, "2_Image_Downloads         images with their SAP name"),
                  (2, "1_Converted_images        .jpg files of the current round"),
                  (2, "3_ZIP_uploads_STEP        zips to upload"),
                  (3, "DONE                    uploaded zips"),
                  (2, "4_Converted_Done          originals (backup)"),
                  (2, "5_Uploaded                archive of everything zipped"),
                  (1, "PDF"), (2, "Safety Data Sheet"), (3, "EN    FR    NL"),
                  (2, "Technical Sheet   …   (one folder per document type)")]),
        ("table", [["Folder", "What for?"],
                   [code("0_Supplier_Downloads"), "Supplier files with their own names, and the list "
                    + code(LIST) + ". After step 2, processed files move to " + code("DONE") + "."],
                   [code("2_Image_Downloads"), "Images with their SAP name, in their own format (.png, .psd …), "
                    "ready to convert."],
                   [code("1_Converted_images"), "The .jpg files of the current round, between step 3 and "
                    "step 4. You can still step in here before zipping."],
                   [code("3_ZIP_uploads_STEP"), "The zips to upload to STEP. Uploaded zips move to "
                    + code("DONE") + "."],
                   [code("4_Converted_Done"), "Backup of the original files after converting, at full size."],
                   [code("5_Uploaded"), "Archive of every .jpg that has been zipped."],
                   [code(r"..\PDF"), "Next to " + code("Images") + ": the renamed documents, per type and "
                    "language (see chapter 9)."]], [50, 120]),
        ("p", "The numbering follows the original folder structure, not the order you work in: "
              "you work 0 → 2 → 1 → 3, and 4 and 5 are archives."),
        ("h2", "The way of one image"),
        ("table", [["After step", "Where is it?"],
                   ["2  Download & rename", code(r"2_Image_Downloads\20570139.psd") + ": the original with its "
                    "SAP name."],
                   ["3  Convert images", code(r"1_Converted_images\20570139.jpg") + " (at most 3000 px). The "
                    "original moves to " + code("4_Converted_Done") + "."],
                   ["4  Make zip files", "In a zip in " + code("3_ZIP_uploads_STEP") + "; the .jpg moves to "
                    + code("5_Uploaded") + "."],
                   ["5  After uploading", "The zip moves to " + code(r"3_ZIP_uploads_STEP\DONE") + "."]],
         [42, 128]),

        ("h1", "4  Starting for the first time"),
        ("steps", [
            f"Double-click {code(EXE)}.",
            "Windows may show a blue <b>\"Windows protected your PC\"</b> screen, because the program is not "
            "signed by a software publisher. Click <b>More info</b>, then <b>Run anyway</b>. If your laptop "
            "does not allow this, ask IT.",
            "At step 1, click <b>Browse…</b> and pick your person folder (e.g. " + code("Jan Peeters") + "). "
            "Picking its " + code("Images") + " folder works too.",
            "Below the folder you see how many images are waiting at each stage.",
            "If your screen is too small for all steps, a scroll bar appears on the right. The messages at the "
            "bottom always stay visible.",
        ]),
        ("pagebreak",),

        ("h1", "5  Working on your own hard drive (recommended)"),
        ("p", "Your person folder lives in Teams and is synced through OneDrive. That works, but everything "
              "the tool creates has to go to SharePoint as well: one round easily produces hundreds of MB of "
              "images and zips, certainly with Photoshop files. If you prefer to work locally, copy the "
              "program and your person folder to your hard drive."),
        ("h2", "Advantages"),
        ("bullets", [
            "<b>Faster.</b> Downloading, converting and zips do not have to sync to SharePoint first.",
            "<b>No locked Excel list.</b> In a Teams folder Excel locks " + code(LIST)
            + " completely while it is open. Locally this is much less of a problem.",
            "<b>No sync problems</b>, such as files that have not been downloaded yet, conflicts, or folders "
            "that turn read-only.",
            "<b>Works without a network.</b> Only downloading from links in step 2 needs internet.",
            "<b>The shared Teams space stays tidy</b>: no large files from every round.",
        ]),
        ("h2", "Step-by-step"),
        ("steps", [
            "Open File Explorer, type " + code("%USERPROFILE%") + " in the address bar and press Enter. "
            "You are now in " + code(r"C:\Users\<your login>") + ".",
            "Create a new folder there called " + code("AssetsConverter") + ". Do <b>not</b> use Documents or "
            "Desktop: on a Lyreco laptop those are synced to OneDrive as well.",
            "Go to " + code(TOOLS) + " and copy " + code(EXE) + " into " + code("AssetsConverter") + ".",
            "Go to PRODUCT CONTENT and copy your <b>whole person folder</b> (e.g. " + code("Jan Peeters")
            + ") into " + code("AssetsConverter") + ". Copy the whole folder, not just " + code("Images")
            + ": the zip files are named after your person folder, and the " + code("PDF") + " folder sits "
            "next to " + code("Images") + ".",
            "Start " + code(EXE) + " from " + code("AssetsConverter") + ". The blue Windows screen may appear "
            "again: <b>More info</b> → <b>Run anyway</b>.",
            "<b>Important:</b> click <b>Browse…</b> and pick the person folder inside " + code("AssetsConverter")
            + ". Otherwise the tool remembers your Teams folder and keeps working there.",
            "Check that the path at step 1 starts with " + code(r"C:\Users\<your login>\AssetsConverter")
            + ". Done.",
        ]),
        ("p", "Your folders then look like this:"),
        ("tree", [(0, r"C:\Users\<your login>\AssetsConverter"), (1, EXE), (1, "Jan Peeters"),
                  (2, "Assets_downloads"), (3, "Images"), (4, "0_Supplier_Downloads  …  5_Uploaded"),
                  (3, "PDF")]),
        ("h2", "What to watch out for"),
        ("bullets", [
            "<b>Your local folder has no cloud backup.</b> A broken or lost laptop means lost work. Copy back "
            "what the team needs after every round (see below).",
            "<b>Colleagues cannot see your progress</b> in Teams while you work locally.",
            "<b>Work in one place per round</b>: locally or in Teams, not both. Otherwise the two folders "
            "drift apart.",
            "<b>New version?</b> Copy the new exe again from " + code(TOOLS) + ". Your old copy does not "
            "update itself.",
        ]),
        ("h2", "After a round: copying back to Teams"),
        ("p", "After uploading to STEP, copy the new files back to your person folder in Teams, so the archive "
              "there stays complete:"),
        ("bullets", [
            "the contents of " + code("5_Uploaded") + " (the archive of what has been uploaded);",
            "the new documents from " + code("PDF") + ", into the same type and language folders;",
            "the report " + code("SAP_code_report_<date>.xlsx") + " from your " + code("Images") + " folder;",
            "the zips from " + code(r"3_ZIP_uploads_STEP\DONE") + ", if your team keeps them.",
        ]),
        ("tip", "Tip", "When copying back, choose <b>Skip these files</b> if Windows asks whether to replace "
                       "existing files. That way you never overwrite anything already in Teams."),

        ("h1", "6  Step by step: one round"),
        ("h2", "Step 1 · Choose your folder"),
        ("p", "Click <b>Browse…</b> and pick your person folder. You only do this once: the tool remembers it. "
              "<b>Open folder</b> opens your " + code("Images") + " folder in File Explorer."),

        ("h2", "Step 2 · Download & rename"),
        ("p", "Use this step for images that do not have a SAP name yet. If your images already have SAP "
              "names, put them straight into " + code("2_Image_Downloads") + " and go to step 3."),
        ("steps", [
            "Click <b>Open list</b>. The tool creates " + code(LIST) + " in " + code("0_Supplier_Downloads")
            + " (if it is not there yet) and opens it in Excel.",
            "Fill in the <b>Images</b> sheet: one row per image. Chapter 7 explains how; chapter 8 covers "
            "variants.",
            "Using supplier files instead of links? Click <b>Open supplier folder</b> and put them in "
            + code("0_Supplier_Downloads") + ".",
            "<b>Save the list and close it in Excel.</b>",
            "Click <b>Download & rename</b>. Every image lands in " + code("2_Image_Downloads")
            + " under its SAP name. The <b>Result</b> column says per row what happened, and the title of "
            "step 2 turns green or orange.",
            "Round finished? Close the list and click <b>Archive list</b>: the tool keeps a copy with the "
            "results in " + code(r"0_Supplier_Downloads\Lists") + " and empties the list for the next round.",
        ]),
        ("h2", "What the tool takes care of in step 2"),
        ("bullets", [
            "<b>The name.</b> From the SAP code and the Image number: 0 → " + code("14731396") + ", 1 → "
            + code("14731396_d1") + ", 2 → " + code("14731396_d2") + ".",
            "<b>The right extension.</b> The tool looks inside the file. A PNG stays " + code(".png")
            + ", a Photoshop file " + code(".psd") + ", whatever the link or the list says. So step 3 "
            "converts it properly, with a white background.",
            "<b>Variants.</b> SAP codes with the same PG ID get the same images automatically (chapter 8).",
            "<b>The largest version.</b> Links containing " + code("/media/catalog/product/cache/…")
            + " give a resized copy on many webshops. The tool fetches the original automatically, for "
            "example 1500 × 1000 px instead of 870 × 580 px.",
            "<b>Websites that refuse automatic downloads</b> (e.g. ansell.com, HTTP 403). The tool then tries "
            "again through Windows itself, as the old macro did. Between two downloads from the same website "
            "the tool waits 2 seconds: asking many files in a short time sometimes gets you blocked for a "
            "while. If a website refuses three times in a row, the tool does not try the rest of that "
            "website.",
            "<b>Links with a question mark</b> (" + code("…PNG?nocache=175…") + ") can be pasted in full.",
            "<b>No image, no file.</b> If a link returns an error page, a maintenance page or a PDF, nothing is "
            "put in " + code("2_Image_Downloads") + ".",
            "<b>Every link only once.</b> If the same link is on 30 rows, it is downloaded once.",
            "<b>Nothing is overwritten.</b> If a SAP name is already in " + code("2_Image_Downloads")
            + ", the row is skipped.",
            "Supplier files whose rows all succeeded move to " + code(r"0_Supplier_Downloads\DONE") + ".",
        ]),

        ("h2", "Step 3 · Convert images"),
        ("p", "Click <b>Convert images</b>. The tool reads .png, .webp, .avif, .tif/.tiff, .gif, .bmp, "
              ".heic/.heif, .psd (Photoshop) and .jpg. Everything becomes a .jpg with a white background in "
              + code("1_Converted_images") + ". The originals move to " + code("4_Converted_Done")
              + " as a backup, and an Excel report is made. Click <b>Open report</b> to see it."),
        ("bullets", [
            "<b>Too large is scaled down.</b> If the longest side is above 3000 px, the image is scaled down to "
            "3000 px, keeping its proportions. A PSD of 2132 × 5000 becomes 1279 × 3000. The full-size original "
            "is in " + code("4_Converted_Done") + ".",
            "<b>Variants</b> get their .jpg here: the tool copies the converted image to every SAP code of the "
            "PG ID.",
            "<b>Photoshop files</b>: the tool uses the merged image Photoshop stores in the file. A 16-bit PSD "
            "cannot be read and stays in " + code("2_Image_Downloads") + ".",
            "<b>Keep originals in 2_Image_Downloads</b>: converts, but leaves the originals where they are.",
            "Of an animated GIF or a multi-page TIFF only the first image is used.",
            "If two versions of the same name exist (e.g. " + code("123.jpg") + " and " + code("123.png")
            + "), the .jpg wins and the other is skipped.",
            "No backup zip is made any more. Old " + code("Images_backup_….zip") + " files can be deleted.",
        ]),

        ("img", "The messages after Convert images: per image what the Asset Guidelines note.", "shots/messages.png", 150),
        ("img", "Only notes on the Asset Guidelines: an information message, not a warning.", "shots/convert_info.png", 105),
        ("h2", "Step 4 · Make zip files"),
        ("p", "Click <b>Make zip files</b>. The .jpg files are bundled into zips of at most 400 in "
              + code("3_ZIP_uploads_STEP") + " and move to the archive " + code("5_Uploaded")
              + ". Click <b>Open zip folder</b> and upload the zips to STEP. The name ends with the date and "
              "time, e.g. " + code("Converted_images_Jan_Peeters_part1_of_1_2026-12-02_143005.zip")
              + ", so a new zip never overwrites an older one, in " + code("DONE") + " neither. "
              "<b>Delete old zip files "
              "first</b> removes zips from an earlier round that are still in the folder."),

        ("h2", "Step 5 · After uploading to STEP"),
        ("p", "Every zip still waiting has its own tick box. Tick the zips you have uploaded to STEP (or click "
              "<b>Tick all</b>) and click <b>Move ticked zips to DONE</b>. They move to "
              + code(r"3_ZIP_uploads_STEP\DONE") + ", so only zips that still need uploading remain. You may "
              "tick the parts of one round at different moments."),

        ("img", "Step 5: the image zip is ticked; the PDF zip is still waiting.", "shots/step5.png", 150),
        ("h2", "Clean up"),
        ("p", "The backup and DONE folders are never emptied by themselves, so they keep growing. Do you "
              "decide they may be emptied, to free space on SharePoint or on your computer? Tick them under "
              "<b>Clean up</b>, at the bottom of the window. Images and PDFs are cleaned up separately: click "
              "<b>Empty ticked image folders</b> or <b>Empty ticked PDF folders</b>. A button only empties the "
              "ticked folders of its own group. Every folder shows how many files it holds and how much space "
              "they take."),
        ("table", [["Group", "Folder", "What is in it?"],
                   ["Images", code("4_Converted_Done"), "The originals after converting."],
                   ["Images", code("5_Uploaded"), "The archive of zipped images. The report then counts the "
                    "images uploaded earlier from zero again."],
                   ["Images", code(r"3_ZIP_uploads_STEP\DONE"), "Uploaded image zips."],
                   ["Images", code(r"0_Supplier_Downloads\DONE"), "Only the supplier images already used."],
                   ["PDF", code(r"PDF\…\DONE"), "The DONE folders in every language folder under PDF."],
                   ["PDF", code(r"PDF\ZIP\DONE"), "Uploaded PDF zips."],
                   ["PDF", code(r"0_Supplier_Downloads\DONE"), "Only the supplier PDFs already used."]],
         [18, 56, 96]),
        ("warn", "Note", "The tool asks whether you are sure first. Everything in the ticked folders is deleted "
                         "for good, not moved to the Recycle Bin of your computer. The folders themselves stay. "
                         "In a Teams folder, SharePoint's recycle bin still keeps the files for a while."),

        ("img", "Clean up with two folders ticked. Every folder shows its number of files and its size.", "shots/cleanup.png", 150),
        ("img", "The question before anything is deleted.", "shots/cleanup_confirm.png", 105),
        ("h1", "7  Working with the Excel list"),
        ("p", "Everything the tool has to do in step 2 is in one Excel file: " + code(LIST) + " in "
              + code("0_Supplier_Downloads") + ". Click <b>Open list</b> to open it; if it does not exist yet, "
              "the tool creates it. It has three sheets, sometimes four:"),
        ("table", [["Sheet", "What for?"],
                   ["Images", "The images: one row per image. Used by <b>Download & rename</b>."],
                   ["PDF", "The documents: one row per document. Used by <b>Download PDFs</b> (chapter 9)."],
                   ["How to", "Explanation and examples. The tool does not read this sheet."],
                   ["Refused links", "Only when a website refused downloads: per picture the link and the "
                    "name to save it as yourself (chapter 11). Goes away by itself when everything worked."]],
         [30, 140]),
        ("h2", "The Images sheet"),
        ("table", [["Column", "What to fill in"],
                   ["SAP Code", "The product's SAP code, e.g. " + code("14731396") + "."],
                   ["PG ID", "Only for variants: the product group from STEP, e.g. " + code("PG_23029680")
                    + ". Empty for a product without variants (chapter 8)."],
                   ["Image number", code("0") + " or empty for the main image, " + code("1") + ", " + code("2")
                    + ", " + code("3") + " … for the detail images."],
                   ["Source", "A link (" + code("https://…") + ") or the supplier's file name. The file is in "
                    + code("0_Supplier_Downloads") + " or already in " + code("2_Image_Downloads")
                    + "; it gets its SAP name."],
                   ["New name", "Leave it empty: the name comes from SAP Code and Image number, and the tool "
                    "fills it in. Only type it for a different name, e.g. " + code("14731396_d1")
                    + " or just " + code("_d1") + ". When filled in, it wins."],
                   ["Result", "Filled in by the tool. Leave it empty."]], [30, 140]),
        ("sheet", images_simple(["OK (original instead of cache)", "OK",
                                    "Failed: not an image"]), IMAGES_W,
         "Example of the Images sheet after <b>Download & rename</b>. The tool makes "
           + code("13169385_d1") + ", " + code("14731396") + ", " + code("14731385") + " and "
           + code("17974475_d2") + "; the last link did not return an image.",
           ["ok", "ok", "ok", "ok", "fail"]),
        ("img", "The Images sheet in Excel after Download & rename, with the Result column.", "shots/excel_images.png", 165),
        ("h2", "Which name does an image get?"),
        ("table", [["SAP Code", "Image number", "New name", "File name"],
                   ["14731396", "0 or empty", "", code("14731396.png")],
                   ["14731396", "1", "", code("14731396_d1.png")],
                   ["14731396", "3", "", code("14731396_d3.psd")],
                   ["14731396", "", code("_d2"), code("14731396_d2.jpg")],
                   ["", "", code("13169385_d1.jpg"), code("13169385_d1.webp") + " (if it is a WebP)"]],
         [30, 30, 40, 70]),
        ("p", "The extension always comes from the file itself, never from the list. A formula in New name, as "
              "in the old macro, is no longer needed."),
        ("h2", "Excel tips"),
        ("bullets", [
            "<b>Paste from STEP as values.</b> Copy the columns SAP Code and PG ID from your STEP export and "
            "paste them into columns A and B with <b>Ctrl+Shift+V</b> (Paste values). That way no formatting "
            "or formulas come along.",
            "<b>No fill down needed.</b> You do not have to copy links down for variants yourself: the tool "
            "does that (chapter 8). One link on several rows is fine too.",
            "<b>Keep the header row.</b> The tool finds the columns by their names in row 1. You may move "
            "columns or add your own (e.g. a remark), as long as the headers stay.",
            "<b>Do not type in Result.</b> That column is overwritten on every run.",
            "<b>Save and close Excel before you click.</b> In a Teams folder Excel locks the file completely; "
            "the tool cannot read it then. You get a message, and nothing has been changed.",
            "<b>If someone opens the list while the tool is working</b>, the results go to a copy "
            + code("Rename_list_result_<date>.xlsx") + " next to it. The files were placed anyway.",
            "<b>Running again is fine.</b> Rows that already succeeded are skipped (yellow). Only what failed "
            "is tried again.",
            "<b>Images already converted or zipped</b> (in " + code("1_Converted_images") + " or "
            + code("5_Uploaded") + ") and PDFs already in " + code("DONE") + " are skipped too. To replace "
            "such an image anyway, delete its .jpg there first.",
            "<b>After a round:</b> close the list and click <b>Archive list</b>. A copy with the Result column "
            "goes to " + code(r"0_Supplier_Downloads\Lists") + " (e.g. "
            + code("Rename_list_2026-10-22_1430.xlsx") + "), and the Images and PDF sheets are empty again, "
            "with their dropdowns. Later you can still see which supplier file belonged to which SAP code.",
        ]),
        ("table", [["Colour in Result", "Meaning"],
                   ["<font color='#2e7d32'><b>Green</b></font>  OK", "Placed. Sometimes with an explanation in "
                    "brackets, e.g. " + code("OK (is PNG, so 14731396.png)") + "."],
                   ["<font color='#a68a00'><b>Yellow</b></font>  Skipped", "Skipped: already there, or a "
                    "repeated row."],
                   ["<font color='#a63a00'><b>Red</b></font>  Failed", "Failed; the text says why (chapter 11)."]],
         [40, 130]),
        ("tip", "A list from an older version?",
         "It is updated by itself as soon as you use <b>Open list</b> or a download button (with the list "
         "closed in Excel): the 'List' sheet is now called 'Images', the columns SAP Code, PG ID and Image "
         "number move to the front, and the PDF sheet is added. Your rows stay."),

        ("h1", "8  Variants with a PG ID"),
        ("p", "Variants of one product, such as sizes or colours, each have their own SAP code in STEP, but the "
              "same PG ID. They share their images and documents. You fill them in only once."),
        ("steps", [
            "From your STEP export, paste the columns SAP Code and PG ID into columns A and B of the Images "
            "sheet.",
            "Per PG ID, pick <b>one</b> SAP code and fill in the images for it: one row per image, with Image "
            "number and Source.",
            "Below them, put the other SAP codes of that PG ID and leave their <b>Source empty</b>. As a fill "
            "down in Excel: a variant takes the rows with a Source directly above it.",
            "Click <b>Download & rename</b>. Every SAP code without Source gets all images of its PG ID, under "
            "its own name.",
        ]),
        ("sheet", images_variants(
            "OK (from 20570139, PG_23029680; copied after conversion)",
            "Failed: no Source, and no row of PG_25380301 has one"), IMAGES_W,
            "Three images for 20570139; the variants 20570128 and 20570117 get them automatically. 7304303 has "
            "no PG ID and works as usual. PG_25380301 has no row with a Source at all.",
         ["ok", "ok", "ok", "ok", "ok", "ok", "fail"]),
        ("table", [["SAP Code", "Gets"],
                   ["20570139", code("20570139") + ", " + code("_d1") + ", " + code("_d2") + " (downloaded)"],
                   ["20570128", code("20570128") + ", " + code("_d1") + ", " + code("_d2") + " (copied)"],
                   ["20570117", code("20570117") + ", " + code("_d1") + ", " + code("_d2") + " (copied)"]],
         [30, 140]),
        ("h2", "How the tool keeps this efficient"),
        ("bullets", [
            "Every link is downloaded once, however many variants there are.",
            "Only the originals land in " + code("2_Image_Downloads") + ". A 45 MB PSD for 30 variants would "
            "otherwise be 1.3 GB. The status line shows the variants separately: "
            + code("To convert: 4 (+132 variants)") + ".",
            "<b>Convert images</b> converts every original once, then copies the .jpg to every variant in "
            + code("1_Converted_images") + ".",
            "Until then the tool remembers which variant gets which image in "
            + code(r"0_Supplier_Downloads\variants_pending.json") + ". That file disappears by itself after "
            "the conversion. <b>Do not delete it</b> while variants are waiting.",
            "A row that has a Source of its own only gets that image; the tool does not add to it.",
            "If two SAP codes of the same PG ID each have a main image, the empty variants get the one from "
            "the first row.",
        ]),
        ("warn", "Note", "Only names that start with a SAP code can be passed to variants. So use SAP Code with "
                         "Image number (or " + code("_d1") + " in New name), not a name of your own."),

        ("h1", "9  Documents (PDF)"),
        ("p", "Safety data sheets, technical sheets and other supplier documents go through the <b>PDF</b> sheet "
              "of the same list. It replaces the 'Create DOC name' sheet of Supplier downloader.xlsm. The "
              "documents are not converted or zipped: they land renamed in the right folder, ready to upload "
              "to STEP."),
        ("steps", [
            "Click <b>Open list</b> and go to the <b>PDF</b> sheet.",
            "Fill in one row per document (see below). Pick Type and Language from a dropdown.",
            "Save the list and close it in Excel.",
            "Below the buttons, choose <b>STEP upload</b> or <b>RPA transfer</b> (see 'STEP or RPA' below).",
            "Click <b>Download PDFs</b> (the second row of buttons in step 2).",
            "Click <b>Open PDF folder</b>: every document is in the folder of its type and language.",
        ]),
        ("table", [["Column", "What to fill in"],
                   ["SAP Code, PG ID", "As on the Images sheet, with the same automatic fill for variants: a "
                    "row with SAP Code and PG ID but no URL gets the documents of the rows of that PG ID directly "
                    "above it."],
                   ["Type", "The document code, from the dropdown (table below)."],
                   ["Language", code("ENBX") + ", " + code("FRBX") + " or " + code("NLBX") + ", from the "
                    "dropdown."],
                   ["Year, Month, Day", "The upload date, e.g. " + code("2026") + " " + code("10") + " "
                    + code("21") + ". Month and day always get two digits in the name."],
                   ["URL", "The link to the PDF, or the name of a PDF in " + code("0_Supplier_Downloads") + "."],
                   ["DOC name", "Shows the name the file will get. Do not type in it."],
                   ["Result", "Filled in by the tool, with the folder the document went to."]], [34, 136]),
        ("sheet", pdf_example("OK (…; from 17206778, PG_15155679)"), PDF_W,
            "Example of the PDF sheet. The variant 17206767 gets the technical sheet of PG_15155679 as "
            + code("TS_ENBX_17206767_2026-10-21.pdf") + ".",
         ["ok", "ok", "ok"]),
        ("img", "The PDF sheet in Excel after Download PDFs. DOC name shows the name of every document.", "shots/excel_pdf.png", 165),
        ("p", "The same document in several languages? Make one block per language: one row with the URL and "
              "the variants below it. Every variant gets the document of its own block."),
        ("sheet", pdf_blocks(), PDF_W,
         "A block for NL and a block for FR. 20570128 and 20570117 each get one NL and one FR sheet.",
         ["ok"] * 6),
        ("h2", "The name and the folder"),
        ("p", "Every document gets " + code("TYPE_LANGUAGE_SAPCODE_YYYY-MM-DD.pdf") + " and lands in "
              + code(r"Assets_downloads\PDF\<type folder>\<EN, FR or NL>") + ". " + code("NLBX") + " goes to "
              + code("NL") + ", " + code("FRBX") + " to " + code("FR") + ", " + code("ENBX") + " to "
              + code("EN") + "."),
        ("table", [["Code", "Document", "Folder in PDF"]] + [[code(c), d, f] for c, d, f in DOC_TYPES],
         [18, 76, 76]),
        ("bullets", [
            "Anything that is not a real PDF (e.g. an error page) is refused: " + code("Failed: not a PDF") + ".",
            "A document with the same name in that folder is not overwritten, but skipped.",
            "A date that does not exist (30 February) or a SAP code with letters gives a clear message in "
            "Result.",
            "Download PDFs does not change the colour of step 2: that is about the images.",
            "Every language folder gets an empty " + code("DONE") + " folder, for the documents you have "
            "uploaded or moved.",
        ]),
        ("img", "The folder PDF\\Technical Sheet\\NL: the documents with their STEP name and the DONE folder.", "shots/explorer_pdf.png", 125),
        ("h2", "STEP or RPA"),
        ("p", "Below the PDF buttons you choose what the names are for. The tool remembers your choice."),
        ("table", [["Choice", "Name", "When?"],
                   ["STEP upload", code("SDS_NLBX_14731396_2026-10-21.pdf"), "You upload the documents to "
                    "STEP yourself."],
                   ["RPA transfer", code("14731396.pdf"), "You drag the documents to the SharePoint folder of "
                    "the robot. Type and language are in the folder name already."]], [30, 66, 74]),
        ("bullets", [
            "With RPA transfer, documents already in the PDF folder with their full STEP name get their SAP "
            "code as name too. Documents in " + code("DONE") + " stay as they are.",
            "If a document with that SAP code is already in the folder, nothing is overwritten: the tool says "
            "so in the messages.",
        ]),
        ("img", "Step 2 with the PDF buttons and the choice STEP upload or RPA transfer.", "shots/step2.png", 150),
        ("h2", "Zipping PDFs for STEP"),
        ("p", "To import the documents with a STEP name into STEP in one go, use zips. This only works with "
              "<b>STEP upload</b>: with RPA transfer the button is grey."),
        ("steps", [
            "Click <b>Make PDF zips</b>. The tool goes through the whole PDF folder and puts every document "
            "with a STEP name that is not in " + code("DONE") + " yet into zips of at most 400, in "
            + code(r"PDF\ZIP") + ".",
            "Every zipped document moves to the " + code("DONE") + " folder next to it, e.g. "
            + code(r"PDF\Safety Data Sheet\NL\DONE") + ". An older file with the same name there is "
            "replaced.",
            "Upload the zips to STEP.",
            "Tick them in step 5 and click <b>Move ticked zips to DONE</b>: they move to "
            + code(r"PDF\ZIP\DONE") + ".",
        ]),
        ("p", "Documents without a STEP name (e.g. " + code("14731396.pdf") + ") are not zipped and stay "
              "where they are; the messages say which."),

        ("img", "The folder PDF\\ZIP after Make PDF zips, with the DONE folder for uploaded zips.", "shots/explorer_zip.png", 125),
        ("h1", "10  The report and the Asset Guidelines"),
        ("p", "After step 3 there is a report " + code("SAP_code_report_<date_time>.xlsx") + " in your "
              + code("Images") + " folder. It covers the current round, variants included."),
        ("table", [["Sheet", "What is in it?"],
                   ["Overview", "Summary of the round, the total in 5_Uploaded and the number of problems."],
                   ["Warnings", "Every problem of the round: one row per file, one column per check, plus "
                    "missing images per SAP code."],
                   ["Matrix", "Per SAP code which images exist (main image, _d1, _d2 …), so you see at a "
                    "glance which one is missing."],
                   ["Guidelines", "Per image: size, dpi, colour, how much of the picture the product fills."],
                   ["SAP codes", "The list of unique SAP codes, ready to copy."],
                   ["Files", "All file names with their SAP code and variant."]], [32, 138]),
        ("p", "Every image is checked against the Lyreco Asset Guidelines. These are <b>notes for "
              "information</b>, not a block: the images are converted and zipped as usual. You decide whether "
              "to look for a better image."),
        ("table", [["Rule", "What does the tool do?"],
                   ["At most 3000 px on the longest side", "<b>Fixes it:</b> larger images are scaled down to "
                    "3000 px when converting."],
                   ["At least 1500 px on the longest side", "Reports it. Enlarging does not make an image sharper."],
                   ["At least 300 dpi", "Reports it, only when the file contains a dpi (otherwise \"unknown\"). "
                    "More than 300 is fine."],
                   ["The product fills at least 90% of the picture", "Reports it. On a background that is not "
                    "white: \"check by eye\"."],
                   ["A real JPEG", "Makes sure of it when converting; reports a fake .jpg file."],
                   ["Name " + code("123456.jpg") + " or " + code("123456_d1.jpg"), "Reports any other name."]],
         [62, 108]),
        ("img", "The Warnings sheet of the report: the notes per image, for information.", "shots/excel_warnings.png", 165),
        ("tip", "Too small?", "Even a supplier's original can be smaller than 1500 px. Ask the supplier for a "
                              "larger image or look for another source."),

        ("h1", "11  Troubleshooting"),
        ("table", [["Message", "What to do"],
                   ["Rename_list.xlsx is open in Excel", "Save the list, close it in Excel and click again. "
                    "Nothing has been changed."],
                   ["…the results are in Rename_list_result_….xlsx", "The list was opened while the tool was "
                    "working. The files were placed; the results are in that copy."],
                   ["Not found in 0_Supplier_Downloads or 2_Image_Downloads", "The file is in neither folder, or "
                    "its name is spelled differently. Upper and lower case and the extension do not matter."],
                   ["Download failed: HTTP 404", "The link does not exist (any more). Copy it again from the "
                    "supplier's website."],
                   ["Check the language: same file as FRBX", "The PDF is the same file as the one in the other "
                    "language. Some websites choose the language themselves, whatever the link says. Open the "
                    "PDF and check its language. If it is wrong: delete the PDF, download it by hand into "
                    "0_Supplier_Downloads and put its name in URL."],
                   ["Download failed: HTTP 403", "The website refuses the download, also through Windows. The tool "
                    "then puts the refused links in Rename_list.xlsx › sheet Refused links, with the name to "
                    "save each picture as. Open the links one by one, save each picture in 0_Supplier_Downloads "
                    "with that name, and click Download & rename again. Nothing else in the list needs to change."],
                   ["Download failed: the website blocks downloads for now; try again later",
                    "The website has blocked the downloads for a while, usually a few hours. Later, open one link "
                    "in your browser: when it shows the image again, click Download & rename again. What already "
                    "worked is skipped."],
                   ["Download failed: website not found", "Typo in the link, or no internet."],
                   ["Failed: path too long for Windows; give the file a shorter name",
                    "The file name is too long for Windows (in a deep Teams folder, more than about 95 "
                    "characters). Give the file a shorter name and put that name in Source."],
                   ["Failed: not an image", "The link returns something else, such as a web page or a PDF. Open "
                    "the link in your browser and copy the address of the image itself (right-click → Copy image "
                    "address). If the supplier's website is down for a while, try again later: rows that "
                    "succeeded are skipped."],
                   ["Failed: not a PDF", "As above, for the PDF sheet."],
                   ["Failed: no Source, and no row of PG_… has one", "No row of that PG ID has a Source. Fill in "
                    "the images for one SAP code of that PG ID."],
                   ["Failed: no name: fill in SAP Code …", "The row has no SAP Code and no New name, or the "
                    "Image number is not a number."],
                   ["Type must be one of … / Language must be one of …", "Pick Type and Language from the "
                    "dropdown."],
                   ["SAP must be a number / … is not a date", "Check SAP Code, Year, Month and Day."],
                   ["Skipped: … already exists", "That name already exists. To replace it, delete the old file "
                    "first."],
                   ["Failed: … already comes from …", "Two different sources get the same name. Change one of "
                    "the two."],
                   ["NOTE: … variant(s) wait for a picture …", "The image of those variants has not been "
                    "converted yet (e.g. because its conversion failed). After a successful conversion they get it."],
                   ["\"Windows protected your PC\"", "More info → Run anyway. If that is not allowed, ask IT."],
                   ["The tool opens the wrong folder", "Click Browse… and pick the right person folder."],
                   ["A file cannot be converted", "It stays in 2_Image_Downloads. The messages at the bottom "
                    "of the window say why (e.g. a 16-bit PSD)."]], [62, 108]),

        ("h1", "12  Good to know"),
        ("bullets", [
            "The tool only works inside the folder you choose. It never touches anyone else's files.",
            "Nothing is deleted without a backup: originals go to " + code("4_Converted_Done")
            + ". No backup zip is made any more.",
            "All messages appear at the bottom of the window, under <b>Messages</b>. Red is an error, "
            "orange a warning.",
            "The tool remembers your last folder in your own Windows profile, not next to the program. "
            "So everyone can use the same exe from " + code("___TOOLS") + ".",
            "Large Photoshop files take longer to download than JPGs; the window stays usable meanwhile.",
        ]),
    ],
}

# ─────────────────────────────────────────────────────────────── Quick guide
# One A4 page per language: the round in five steps and what to fill in in
# Excel, for next to the keyboard. Everything else is in the manual.

# The quick guide's text is a size smaller than the manual's, to fit one page.
QUICK_SIZES = {"p": (9, 12.5), "cell": (8.5, 11), "cellb": (8.5, 11), "caption": (8.5, 11)}


def build_quick(path, Q):
    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=20 * mm, rightMargin=20 * mm,
                            topMargin=19 * mm, bottomMargin=16 * mm, title=Q["doc_title"],
                            author="Lyreco Benelux - Product Content", subject=Q["doc_title"])
    saved = {name: (S[name].fontSize, S[name].leading, S[name].spaceAfter) for name in QUICK_SIZES}
    try:
        for name, (size, leading) in QUICK_SIZES.items():
            S[name].fontSize, S[name].leading = size, leading
        S["p"].spaceAfter = 3
        story = [p(Q["doc_title"], "qtitle"), Spacer(1, 1), p(Q["subtitle"], "caption"), Spacer(1, 3)]
        story += keep_headings([Heading(b[1], "qh", 0) if b[0] == "h" else flowable(b)
                                for b in Q["body"]])
        doc.build(story, onFirstPage=page_frame(Q["footer"]), onLaterPages=page_frame(Q["footer"]))
    finally:
        for name, (size, leading, after) in saved.items():
            S[name].fontSize, S[name].leading, S[name].spaceAfter = size, leading, after
    if doc.page != 1:
        print(f"WARNING: {path.name} is {doc.page} pages; shorten it to one")


S["qtitle"] = ParagraphStyle("qtitle", fontName="Segoe-Bold", fontSize=18, leading=22, textColor=BLUE)
S["qh"] = ParagraphStyle("qh", fontName="Segoe-Bold", fontSize=11, leading=14, textColor=BLUE,
                         spaceBefore=6, spaceAfter=3)

QUICK_SHEET = [
    ["SAP Code", "PG ID", "Image number", "Source", "Result"],
    ["20570139", "PG_23029680", "0", xcode(FRISTADS + "front_01.psd"), "OK"],
    ["20570139", "PG_23029680", "1", xcode(FRISTADS + "back_01.psd"), "OK"],
    ["20570128", "PG_23029680", "", "", "OK (from 20570139, PG_23029680; …)"],
    ["7304303", "", "0", xcode("24-185_d0.jpg"), "OK"],
]
QUICK_W = [17, 22, 17, 62, 45]

QUICK_NL = {
    "doc_title": "Snelstart Assets Converter for STEP",
    "subtitle": "Eén ronde op één pagina. Alle details staan in de handleiding.",
    "footer": "Lyreco Benelux · Product Content · Snelstart Assets Converter for STEP",
    "body": [
        ("h", "Eén ronde in 5 stappen"),
        ("table", [["Stap", "Wat doe je?"],
                   ["1  Choose your folder", "<b>Browse…</b> en kies je persoonsmap. Eenmalig: de tool onthoudt hem."],
                   ["2  Download & rename", "<b>Open list</b> → vul het tabblad <b>Images</b> in (zie hieronder) → "
                    "<b>opslaan en Excel sluiten</b> → <b>Download & rename</b>. De beelden komen met hun SAP-naam "
                    "in " + code("2_Image_Downloads") + "."],
                   ["3  Convert images", "<b>Convert images</b>: .jpg met witte achtergrond, maximaal 3000 px, in "
                    + code("1_Converted_images") + ". <b>Open report</b>: welke beelden ontbreken, en "
                    "meldingen over de Asset Guidelines (ter info: ze houden niets tegen)."],
                   ["4  Make zip files", "<b>Make zip files</b> → <b>Open zip folder</b> → laad de zips op in STEP."],
                   ["5  After uploading", "Vink de opgeladen zips aan → <b>Move ticked zips to DONE</b>."]],
         [40, 130]),
        ("h", "De Excel-lijst: tabblad Images"),
        ("bullets", [
            "Plak <b>SAP Code</b> en <b>PG ID</b> uit STEP in kolom A en B (<b>Ctrl+Shift+V</b>, plakken als waarden).",
            "<b>Image number</b>: " + code("0") + " of leeg = hoofdbeeld (" + code("20570139") + "), " + code("1") + " = "
            + code("20570139_d1") + ", " + code("2") + " = " + code("_d2") + " … De tool vult New name in.",
            "<b>Source</b>: een link of een leveranciersbestandsnaam (bestand in " + code("0_Supplier_Downloads")
            + " of " + code("2_Image_Downloads") + ").",
            "<b>Varianten</b>: vul de beelden in voor één SAP-code van de PG ID en zet de andere SAP-codes "
            "eronder met <b>Source leeg</b>. Ze krijgen dezelfde beelden onder hun eigen naam.",
        ]),
        ("sheet", QUICK_SHEET, QUICK_W, None, ["ok", "ok", "ok", "ok"]),
        ("h", "Documenten: tabblad PDF"),
        ("p", "Per document: SAP Code, PG ID, <b>Type</b> en <b>Language</b> (keuzelijst), Year, Month, Day en "
              "URL → opslaan en sluiten → <b>Download PDFs</b>. Resultaat: " + code("TS_NLBX_20570139_2026-10-21.pdf") + " in "
              + code(r"PDF\Technical Sheet\NL") + ". Meerdere talen: één blok per taal, met de varianten "
              "onder de rij met de URL."),
        ("h", "Kleuren en meldingen"),
        ("table", [["Wat zie je?", "Wat betekent het / wat doe je?"],
                   ["Kleuren", "Titel groen = gelukt, oranje 84/87 = deels gelukt. Result groen = OK, geel = "
                    "overgeslagen (bestaat al), rood = mislukt, met de reden."],
                   ["Rename_list.xlsx is open in Excel", "Opslaan, Excel sluiten en opnieuw klikken."],
                   ["HTTP 403 · Failed: not an image", "403: afbeeldingen uit tabblad Refused links opslaan in "
                    "0_Supplier_Downloads met de naam ernaast. Anders: zelf downloaden, naam als Source."],
                   ["no Source, and no row of PG_… has one", "Vul de beelden in voor één SAP-code van die PG ID."],
                   ["Opnieuw draaien? Volgende ronde?", "Mag altijd: wat al gelukt is, wordt overgeslagen. Na een "
                    "ronde: lijst sluiten → <b>Archive list</b>."]],
         [58, 112]),
    ],
}

QUICK_EN = {
    "doc_title": "Quick guide Assets Converter for STEP",
    "subtitle": "One round on one page. All details are in the user manual.",
    "footer": "Lyreco Benelux · Product Content · Quick guide Assets Converter for STEP",
    "body": [
        ("h", "One round in 5 steps"),
        ("table", [["Step", "What to do"],
                   ["1  Choose your folder", "<b>Browse…</b> and pick your person folder. Once: the tool remembers it."],
                   ["2  Download & rename", "<b>Open list</b> → fill in the <b>Images</b> sheet (see below) → "
                    "<b>save and close Excel</b> → <b>Download & rename</b>. The images land in "
                    + code("2_Image_Downloads") + " under their SAP name."],
                   ["3  Convert images", "<b>Convert images</b>: .jpg with a white background, at most 3000 px, in "
                    + code("1_Converted_images") + ". <b>Open report</b>: which images are missing, and notes "
                    "on the Asset Guidelines (for information: they hold nothing back)."],
                   ["4  Make zip files", "<b>Make zip files</b> → <b>Open zip folder</b> → upload the zips to STEP."],
                   ["5  After uploading", "Tick the uploaded zips → <b>Move ticked zips to DONE</b>."]],
         [40, 130]),
        ("h", "The Excel list: Images sheet"),
        ("bullets", [
            "Paste <b>SAP Code</b> and <b>PG ID</b> from STEP into columns A and B (<b>Ctrl+Shift+V</b>, paste "
            "values).",
            "<b>Image number</b>: " + code("0") + " or empty = main image (" + code("20570139") + "), " + code("1") + " = "
            + code("20570139_d1") + ", " + code("2") + " = " + code("_d2") + " … The tool fills in New name.",
            "<b>Source</b>: a link or the supplier's file name (file in " + code("0_Supplier_Downloads")
            + " or " + code("2_Image_Downloads") + ").",
            "<b>Variants</b>: fill in the images for one SAP code of the PG ID and put the other SAP codes "
            "below with <b>Source empty</b>. They get the same images under their own name.",
        ]),
        ("sheet", QUICK_SHEET, QUICK_W, None, ["ok", "ok", "ok", "ok"]),
        ("h", "Documents: PDF sheet"),
        ("p", "Per document: SAP Code, PG ID, <b>Type</b> and <b>Language</b> (dropdown), Year, Month, Day and "
              "URL → save and close → <b>Download PDFs</b>. Result: " + code("TS_NLBX_20570139_2026-10-21.pdf") + " in "
              + code(r"PDF\Technical Sheet\NL") + ". Several languages: one block per language, with the "
              "variants below the row with the URL."),
        ("h", "Colours and messages"),
        ("table", [["What you see", "What it means / what to do"],
                   ["Colours", "Title green = done, orange 84/87 = partly done. Result green = OK, yellow = "
                    "skipped (already there), red = failed, with the reason."],
                   ["Rename_list.xlsx is open in Excel", "Save, close Excel and click again."],
                   ["HTTP 403 · Failed: not an image", "403: save the pictures from sheet Refused links in "
                    "0_Supplier_Downloads with the name next to them. Else: download it yourself, name as Source."],
                   ["no Source, and no row of PG_… has one", "Fill in the images for one SAP code of that PG ID."],
                   ["Run again? Next round?", "Always fine: what already succeeded is skipped. After a round: "
                    "close the list → <b>Archive list</b>."]],
         [58, 112]),
    ],
}

build(OUT / "Handleiding_Assets_Converter_for_STEP_NL.pdf", NL)
build(OUT / "Manual_Assets_Converter_for_STEP_EN.pdf", EN)
build_quick(OUT / "Snelstart_Assets_Converter_for_STEP_NL.pdf", QUICK_NL)
build_quick(OUT / "Quick_guide_Assets_Converter_for_STEP_EN.pdf", QUICK_EN)
print(f"Manual and quick guide written to {OUT}")
