r"""
Builds the user manual of Image Converter for STEP as two PDFs, Dutch and
English, with bookmarks per chapter. Run make_manual.bat rather than this.

    python make_manual.py [output folder]

Without a folder the PDFs land in manual\output. The version number comes
from version.py, so after a release only the text needs checking: rebuild,
read it through, and copy the PDFs to the Handleiding_Collect_Assets folder.

app.png is a screenshot of the window (steps 1 to 3). Replace it when the
window changes.
"""
import sys
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (Image, KeepTogether, ListFlowable, ListItem, PageBreak,
                                Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle)

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from version import APP_VERSION as V  # noqa: E402

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "output"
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

S = {
    "title": ParagraphStyle("title", fontName="Segoe-Bold", fontSize=26, leading=31, textColor=BLUE),
    "subtitle": ParagraphStyle("subtitle", fontName="Segoe", fontSize=13, leading=18, textColor=MUTED),
    "h1": ParagraphStyle("h1", fontName="Segoe-Bold", fontSize=16, leading=21, textColor=BLUE,
                         spaceBefore=14, spaceAfter=6),
    "h2": ParagraphStyle("h2", fontName="Segoe-Bold", fontSize=12, leading=16, textColor=BLUE,
                         spaceBefore=10, spaceAfter=4),
    "p": ParagraphStyle("p", fontName="Segoe", fontSize=10, leading=14.5, textColor=TEXT,
                        spaceAfter=5, alignment=TA_LEFT),
    "cell": ParagraphStyle("cell", fontName="Segoe", fontSize=9, leading=12.5, textColor=TEXT),
    "cellb": ParagraphStyle("cellb", fontName="Segoe-Bold", fontSize=9, leading=12.5, textColor=BLUE),
    "box": ParagraphStyle("box", fontName="Segoe", fontSize=9.5, leading=13.5, textColor=TEXT),
    "toc": ParagraphStyle("toc", fontName="Segoe", fontSize=10.5, leading=17, textColor=TEXT),
}


def code(text):
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return f'<font name="Consolas" size="9">{text}</font>'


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
        canvas.drawString(20 * mm, h - 7.8 * mm, "Image Converter for STEP")
        canvas.setFont("Segoe", 9)
        canvas.drawRightString(w - 20 * mm, h - 7.8 * mm, V)
        canvas.setFillColor(MUTED)
        canvas.setFont("Segoe", 8.5)
        canvas.drawString(20 * mm, 10 * mm, footer)
        canvas.drawRightString(w - 20 * mm, 10 * mm, str(doc.page))
        canvas.restoreState()
    return draw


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
    for block in T["body"]:
        kind = block[0]
        if kind == "h1":
            story.append(Heading(block[1], "h1", 0))
        elif kind == "h2":
            story.append(Heading(block[1], "h2", 1))
        elif kind == "p":
            story.append(p(block[1]))
        elif kind == "bullets":
            story.append(bullets(block[1]))
        elif kind == "steps":
            story.append(bullets(block[1], numbered=True))
        elif kind == "table":
            story.append(table(block[1], block[2]))
        elif kind == "tip":
            story.append(box(block[1], block[2], "tip"))
        elif kind == "warn":
            story.append(box(block[1], block[2], "warn"))
        elif kind == "tree":
            lines = "<br/>".join("&nbsp;" * (4 * depth) + code(t) for depth, t in block[1])
            t = Table([[Paragraph(lines, S["box"])]], colWidths=[170 * mm])
            t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), SOFT),
                                   ("LEFTPADDING", (0, 0), (-1, -1), 10),
                                   ("TOPPADDING", (0, 0), (-1, -1), 7),
                                   ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
            story += [t, Spacer(1, 8)]
        elif kind == "img":
            img = Image(str(SHOT), width=150 * mm, height=150 * mm * 648 / 900)
            story.append(KeepTogether([Spacer(1, 4), img, Spacer(1, 3), p(block[1], "subtitle"),
                                       Spacer(1, 6)]))
        elif kind == "pagebreak":
            story.append(PageBreak())
    frame = page_frame(T["footer"])

    def first(canvas, doc):
        frame(canvas, doc)
        canvas.showOutline()      # open with the bookmarks panel visible

    doc.build(story, onFirstPage=first, onLaterPages=frame)


TOOLS = r"PRODUCT CONTENT\___TOOLS\Image Converter for STEP"
EXE = f"Image_Converter_for_STEP_v{V}.exe"

# ─────────────────────────────────────────────────────────────── Nederlands
NL = {
    "doc_title": "Handleiding Image Converter for STEP",
    "subtitle": f"Versie {V} · Productafbeeldingen klaarmaken voor STEP, van leverancierslink tot zip",
    "footer": f"Lyreco Benelux · Product Content · Handleiding Image Converter for STEP {V}",
    "toc_head": "Inhoud",
    "toc": ["Wat doet de tool?", "Wat heb je nodig?", "Je mappen", "De eerste keer starten",
            "Werken op je eigen harde schijf (aanbevolen)", "Stap voor stap: één ronde",
            "Het rapport en de Asset Guidelines", "Problemen oplossen", "Goed om te weten"],
    "body": [
        ("h1", "1  Wat doet de tool?"),
        ("p", "Image Converter for STEP is een klein Windows-programma dat productafbeeldingen klaarmaakt "
              "voor upload naar STEP. Je hebt geen Python of installatie nodig: het is één bestand dat je "
              "dubbelklikt. Je klikt de stappen van boven naar onder af:"),
        ("table", [["Stap", "Wat gebeurt er?"],
                   ["1  Kies je map", "Je kiest je eigen persoonsmap. De tool onthoudt die voor de volgende keer."],
                   ["2  Download & rename", "Afbeeldingen van leveranciers (via een link of als bestand) krijgen "
                    "hun SAP-naam en komen in " + code("2_Image_Downloads") + "."],
                   ["3  Convert images", "Alles wordt een .jpg met witte achtergrond, gecontroleerd tegen de "
                    "Lyreco Asset Guidelines, met een Excel-rapport."],
                   ["4  Make zip files", "De afbeeldingen worden gebundeld in zip-bestanden van maximaal 400 stuks."],
                   ["5  After uploading", "Zips die je in STEP hebt opgeladen, vink je af. Ze gaan naar "
                    + code("DONE") + "."]], [42, 128]),
        ("img", "De Image Converter met de eerste drie stappen. Stap 4 en 5 staan eronder."),
        ("p", "Stap 2 vervangt de Excel-macro's <b>RENAME.xlsm</b> en <b>Supplier downloader.xlsm</b>. "
              "Je hoeft geen paden meer te kopiëren en plakken: de tool kent je map al."),

        ("h1", "2  Wat heb je nodig?"),
        ("bullets", [
            f"<b>Het programma</b>: {code(EXE)} in {code(TOOLS)}. Gebruik altijd het hoogste versienummer.",
            "<b>Je persoonsmap</b> in PRODUCT CONTENT, bijvoorbeeld " + code(r"PRODUCT CONTENT\Jan Peeters")
            + ", met daarin " + code(r"Assets_downloads\Images") + ".",
            "<b>Excel</b>, voor de lijst in stap 2 en het rapport in stap 3.",
            "<b>Internet</b>, alleen voor het downloaden via links in stap 2. Al de rest werkt ook offline.",
        ]),

        ("h1", "3  Je mappen"),
        ("p", "Iedereen heeft dezelfde mappen in " + code(r"<jouw naam>\Assets_downloads\Images") + ". "
              "Ontbreekt er een map, dan maakt de tool ze zelf aan."),
        ("table", [["Map", "Waarvoor?"],
                   [code("0_Supplier_Downloads"), "Leveranciersbestanden met hun eigen naam, en de lijst "
                    + code("Rename_list.xlsx") + ". Na stap 2 gaan verwerkte bestanden naar " + code("DONE") + "."],
                   [code("2_Image_Downloads"), "Afbeeldingen met hun SAP-naam, klaar om te converteren."],
                   [code("1_Converted_images"), "De .jpg's van de huidige ronde, tussen stap 3 en stap 4. "
                    "Hier kun je nog ingrijpen voor je zipt."],
                   [code("3_ZIP_uploads_STEP"), "De zips om op te laden in STEP. Opgeladen zips gaan naar "
                    + code("DONE") + "."],
                   [code("4_Converted_Done"), "Back-up van de originele bestanden na het converteren."],
                   [code("5_Uploaded"), "Archief van alle .jpg's die al gezipt zijn."]], [50, 120]),
        ("p", "De nummering volgt de oorspronkelijke mappenstructuur, niet de volgorde van werken: "
              "je werkt 0 → 2 → 1 → 3, en 4 en 5 zijn archief."),

        ("h1", "4  De eerste keer starten"),
        ("steps", [
            f"Dubbelklik op {code(EXE)}.",
            "Windows toont misschien een blauw scherm <b>\"Windows protected your PC\"</b>. Dat komt omdat het "
            "programma niet door een softwareleverancier ondertekend is. Klik op <b>More info</b> en dan op "
            "<b>Run anyway</b>. Mag dat niet op je laptop, vraag het dan aan IT.",
            "Klik bij stap 1 op <b>Browse…</b> en kies je persoonsmap (bv. " + code("Jan Peeters") + "). "
            "Je " + code("Images") + "-map kiezen mag ook.",
            "Onder de map zie je hoeveel afbeeldingen er in elke fase wachten.",
        ]),
        ("pagebreak",),

        ("h1", "5  Werken op je eigen harde schijf (aanbevolen)"),
        ("p", "Je persoonsmap staat in Teams en wordt via OneDrive gesynchroniseerd. Dat werkt, maar alles "
              "wat de tool maakt, moet ook naar SharePoint: één ronde maakt al snel honderden MB aan back-ups "
              "en zips. Werk je liever lokaal, kopieer dan het programma en je persoonsmap naar je harde schijf."),
        ("h2", "Voordelen"),
        ("bullets", [
            "<b>Sneller.</b> Converteren, back-ups en zips gaan niet eerst via de synchronisatie naar SharePoint.",
            "<b>Geen vergrendelde Excel-lijst.</b> In een Teams-map vergrendelt Excel " + code("Rename_list.xlsx")
            + " volledig zolang hij open staat. Lokaal heb je daar veel minder last van.",
            "<b>Geen synchronisatieproblemen</b>, zoals bestanden die nog niet gedownload zijn, conflicten of "
            "mappen die alleen-lezen worden.",
            "<b>Werkt zonder netwerk.</b> Alleen downloaden via links in stap 2 heeft internet nodig.",
            "<b>De gedeelde Teams-ruimte blijft opgeruimd</b>: geen grote back-up-zips van elke ronde.",
        ]),
        ("h2", "Stappenplan"),
        ("steps", [
            "Open de Verkenner en typ in de adresbalk " + code("%USERPROFILE%") + " en druk op Enter. "
            "Je zit nu in " + code(r"C:\Users\<jouw login>") + ".",
            "Maak daar een nieuwe map " + code("ImageConverter") + ". Gebruik <b>niet</b> Documenten of "
            "Bureaublad: op een Lyreco-laptop worden die ook naar OneDrive gesynchroniseerd.",
            "Ga naar " + code(TOOLS) + " en kopieer " + code(EXE) + " naar " + code("ImageConverter") + ".",
            "Ga naar PRODUCT CONTENT en kopieer je <b>hele persoonsmap</b> (bv. " + code("Jan Peeters")
            + ") naar " + code("ImageConverter") + ". Kopieer de hele map, niet alleen " + code("Images")
            + ": de naam van de zip-bestanden komt van je persoonsmap.",
            "Start " + code(EXE) + " uit " + code("ImageConverter") + ". Het blauwe Windows-scherm kan "
            "opnieuw verschijnen: <b>More info</b> → <b>Run anyway</b>.",
            "<b>Belangrijk:</b> klik op <b>Browse…</b> en kies de persoonsmap in " + code("ImageConverter")
            + ". De tool onthoudt anders je Teams-map en blijft daarin werken.",
            "Controleer dat het pad bij stap 1 begint met " + code(r"C:\Users\<jouw login>\ImageConverter")
            + ". Klaar.",
        ]),
        ("p", "Je mappen zien er dan zo uit:"),
        ("tree", [(0, r"C:\Users\<jouw login>\ImageConverter"), (1, EXE), (1, "Jan Peeters"),
                  (2, "Assets_downloads"), (3, "Images"), (4, "0_Supplier_Downloads  …  5_Uploaded")]),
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
            "Klik op <b>Open list</b>. De tool maakt " + code("Rename_list.xlsx") + " in "
            + code("0_Supplier_Downloads") + " (als die er nog niet is) en opent hem in Excel.",
            "Vul per afbeelding één rij in. In het tabblad <b>How to</b> staan voorbeelden.",
            "Gebruik je bestanden van de leverancier in plaats van links? Klik op <b>Open supplier folder</b> "
            "en zet ze in " + code("0_Supplier_Downloads") + ".",
            "<b>Sla de lijst op en sluit hem in Excel.</b>",
            "Klik op <b>Download & rename</b>. Elke afbeelding komt met haar SAP-naam in "
            + code("2_Image_Downloads") + ". In de kolom <b>Result</b> staat per rij wat er gebeurd is.",
            "Maak de lijst leeg voor de volgende ronde.",
        ]),
        ("table", [["Source", "New name", "Result (ingevuld door de tool)"],
                   [code("https://www.safetyjogger.com/…/X0600-BLK-HR03.PNG"), code("23453113_d3"),
                    "OK"],
                   [code("https://zollwebstore.com/media/catalog/product/cache/…/8900-0807-01_full.jpg"),
                    code("13169385_d1.jpg"), "OK (original instead of cache)"],
                   [code("24-185_d0.jpg"), code("14731396.jpg"), "OK"],
                   [code("24-185_d0.jpg"), code("14731385.jpg"), "OK"]], [86, 32, 52]),
        ("p", "<b>Source</b> is een link (" + code("https://…") + ") of de naam van een bestand in "
              + code("0_Supplier_Downloads") + ". <b>New name</b> is de SAP-naam: " + code("14731396")
              + " voor de hoofdafbeelding, " + code("14731396_d1") + ", " + code("_d2") + " … voor de "
              "detailafbeeldingen. Eén bron mag op meerdere rijen staan, voor meerdere SAP-codes."),
        ("h2", "Wat de tool in stap 2 voor je regelt"),
        ("bullets", [
            "<b>De juiste extensie.</b> De tool kijkt in het bestand zelf. Een PNG die je in de lijst "
            + code(".jpg") + " noemt, wordt " + code(".png") + ". Zo zet stap 3 hem correct om, met een witte "
            "achtergrond. De extensie die je in de lijst typt, maakt dus niet uit.",
            "<b>De grootste versie.</b> Links met " + code("/media/catalog/product/cache/…") + " geven bij "
            "veel webshops een verkleinde kopie. De tool haalt automatisch het origineel op, bijvoorbeeld "
            "1500 × 1000 px in plaats van 870 × 580 px.",
            "<b>Links met een vraagteken</b> (" + code("…PNG?nocache=175…") + ") mag je gewoon volledig "
            "plakken.",
            "<b>Geen afbeelding, geen bestand.</b> Geeft een link een foutpagina of een PDF terug, dan zet de "
            "tool niets in " + code("2_Image_Downloads") + ".",
            "<b>Niets wordt overschreven.</b> Staat een SAP-naam al in " + code("2_Image_Downloads")
            + ", dan wordt de rij overgeslagen.",
            "Leveranciersbestanden waarvoor alle rijen gelukt zijn, gaan naar "
            + code(r"0_Supplier_Downloads\DONE") + ".",
        ]),

        ("h2", "Stap 3 · Convert images"),
        ("p", "Klik op <b>Convert images</b>. De tool leest .png, .webp, .avif, .tif/.tiff, .gif, .bmp, "
              ".heic/.heif en .jpg. Alles wordt een .jpg met witte achtergrond in "
              + code("1_Converted_images") + ". De originelen gaan als back-up naar "
              + code("4_Converted_Done") + ", en er wordt een Excel-rapport gemaakt. Klik op "
              "<b>Open report</b> om het te bekijken."),
        ("bullets", [
            "<b>Keep originals in 2_Image_Downloads</b>: converteren, maar de originelen laten staan.",
            "Van een geanimeerde GIF of een TIFF met meerdere pagina's wordt alleen het eerste beeld gebruikt.",
            "Bestaan er twee versies van dezelfde naam (bv. " + code("123.jpg") + " en " + code("123.png")
            + "), dan wint de .jpg en wordt de andere overgeslagen.",
        ]),

        ("h2", "Stap 4 · Make zip files"),
        ("p", "Klik op <b>Make zip files</b>. De .jpg's worden gebundeld in zips van maximaal 400 in "
              + code("3_ZIP_uploads_STEP") + " en verhuizen naar het archief " + code("5_Uploaded")
              + ". Klik op <b>Open zip folder</b> en laad de zips op in STEP. Met <b>Delete old zip files "
              "first</b> verwijder je eerst zips van een vorige ronde die nog in de map staan."),

        ("h2", "Stap 5 · After uploading to STEP"),
        ("p", "Elke zip die nog wacht, heeft een vinkje. Vink de zips aan die je in STEP hebt opgeladen "
              "(of klik op <b>Tick all</b>) en klik op <b>Move ticked zips to DONE</b>. Ze gaan naar "
              + code(r"3_ZIP_uploads_STEP\DONE") + ", zodat alleen de zips blijven staan die nog moeten."),
        ("h1", "7  Het rapport en de Asset Guidelines"),
        ("p", "Na stap 3 staat er een rapport " + code("SAP_code_report_<datum_tijd>.xlsx") + " in je "
              + code("Images") + "-map. Het gaat over de huidige ronde."),
        ("table", [["Tabblad", "Wat staat erin?"],
                   ["Overview", "Samenvatting van de ronde, het totaal in 5_Uploaded en het aantal problemen."],
                   ["Warnings", "Elk probleem van de ronde: één rij per bestand, één kolom per controle, "
                    "en ontbrekende afbeeldingen per SAP-code."],
                   ["Matrix", "Per SAP-code welke afbeeldingen er zijn (hoofdafbeelding, _d1, _d2 …). "
                    "Zo zie je meteen welke ontbreekt."],
                   ["Guidelines", "Per afbeelding: grootte, dpi, kleur, hoeveel van het beeld het product vult."],
                   ["SAP codes", "De lijst unieke SAP-codes, klaar om te kopiëren."],
                   ["Files", "Alle bestandsnamen met hun SAP-code en variant."]], [32, 138]),
        ("p", "Elke afbeelding wordt gecontroleerd tegen de Lyreco Asset Guidelines. De tool past niets "
              "aan, hij meldt alleen:"),
        ("bullets", [
            "1500 tot 3000 px aan de langste zijde;",
            "minstens 300 dpi (alleen als het bestand een dpi bevat, anders \"unknown\");",
            "het product vult minstens 90% van het beeld (op een niet-witte achtergrond: \"check by eye\");",
            "een echte JPEG;",
            "een naam als " + code("123456.jpg") + " of " + code("123456_d1.jpg") + ".",
        ]),
        ("tip", "Te klein?", "Ook het origineel van een leverancier kan kleiner zijn dan 1500 px. "
                             "Vraag dan een grotere afbeelding aan de leverancier of zoek een andere bron."),

        ("h1", "8  Problemen oplossen"),
        ("table", [["Melding", "Wat doe je?"],
                   ["Rename_list.xlsx is open in Excel", "Sla de lijst op, sluit hem in Excel en klik opnieuw op "
                    "<b>Download & rename</b>. Er is niets veranderd."],
                   ["…the results are in Rename_list_result_….xlsx", "De lijst werd geopend terwijl de tool bezig "
                    "was. De afbeeldingen zijn wel geplaatst; de resultaten staan in die kopie."],
                   ["Not found in 0_Supplier_Downloads", "Het bestand staat niet in de map, of de naam is anders "
                    "gespeld. Hoofdletters maken niet uit."],
                   ["Download failed: HTTP 404", "De link bestaat niet (meer). Kopieer de link opnieuw van de "
                    "website van de leverancier."],
                   ["Download failed: HTTP 403", "De website weigert de download. Download het bestand met je "
                    "browser, zet het in 0_Supplier_Downloads en gebruik de bestandsnaam als Source."],
                   ["Download failed: website not found", "Typfout in de link, of geen internet."],
                   ["Failed: not an image", "De link geeft geen afbeelding, maar bv. een webpagina of een PDF. "
                    "Open de link in je browser en kopieer het adres van de afbeelding zelf "
                    "(rechtermuisklik → Afbeeldingsadres kopiëren)."],
                   ["Skipped: … already exists", "Die SAP-naam staat al in 2_Image_Downloads. Wil je hem "
                    "vervangen, verwijder dan eerst het oude bestand."],
                   ["Failed: … already comes from …", "Twee verschillende bronnen krijgen dezelfde SAP-naam. "
                    "Pas een van de twee namen aan."],
                   ["\"Windows protected your PC\"", "More info → Run anyway. Mag dat niet, vraag het aan IT."],
                   ["De tool opent de verkeerde map", "Klik op Browse… en kies de juiste persoonsmap."],
                   ["Een bestand kan niet geconverteerd worden", "Het blijft in 2_Image_Downloads staan. "
                    "De meldingen onderaan het venster zeggen waarom."]], [58, 112]),

        ("h1", "9  Goed om te weten"),
        ("bullets", [
            "De tool werkt alleen in de map die jij kiest. Hij raakt nooit bestanden van anderen aan.",
            "Niets wordt verwijderd zonder back-up: originelen gaan naar " + code("4_Converted_Done")
            + ", en voor elke conversie wordt een back-up-zip gemaakt van " + code("2_Image_Downloads") + ".",
            "Alle meldingen verschijnen onderaan het venster, in het vak <b>Messages</b>. Rood is een fout, "
            "oranje een waarschuwing.",
            "De tool onthoudt je laatst gebruikte map in je eigen Windows-profiel, niet naast het programma. "
            "Iedereen kan dus dezelfde exe uit " + code("___TOOLS") + " gebruiken.",
        ]),
    ],
}

# ─────────────────────────────────────────────────────────────── English
EN = {
    "doc_title": "User manual Image Converter for STEP",
    "subtitle": f"Version {V} · Getting product images ready for STEP, from supplier link to zip file",
    "footer": f"Lyreco Benelux · Product Content · User manual Image Converter for STEP {V}",
    "toc_head": "Contents",
    "toc": ["What does the tool do?", "What do you need?", "Your folders", "Starting for the first time",
            "Working on your own hard drive (recommended)", "Step by step: one round",
            "The report and the Asset Guidelines", "Troubleshooting", "Good to know"],
    "body": [
        ("h1", "1  What does the tool do?"),
        ("p", "Image Converter for STEP is a small Windows program that gets product images ready for upload "
              "to STEP. It needs no Python and no installation: it is one file you double-click. You work "
              "through the steps from top to bottom:"),
        ("table", [["Step", "What happens?"],
                   ["1  Choose your folder", "You pick your own person folder. The tool remembers it for "
                    "next time."],
                   ["2  Download & rename", "Supplier images (from a link or as a file) get their SAP name and "
                    "land in " + code("2_Image_Downloads") + "."],
                   ["3  Convert images", "Everything becomes a .jpg with a white background, checked against "
                    "the Lyreco Asset Guidelines, with an Excel report."],
                   ["4  Make zip files", "The images are bundled into zip files of at most 400."],
                   ["5  After uploading", "Tick the zips you have uploaded to STEP. They move to "
                    + code("DONE") + "."]], [42, 128]),
        ("img", "The Image Converter showing the first three steps. Steps 4 and 5 are below them."),
        ("p", "Step 2 replaces the Excel macros <b>RENAME.xlsm</b> and <b>Supplier downloader.xlsm</b>. "
              "No more copying and pasting folder paths: the tool already knows your folder."),

        ("h1", "2  What do you need?"),
        ("bullets", [
            f"<b>The program</b>: {code(EXE)} in {code(TOOLS)}. Always use the highest version number.",
            "<b>Your person folder</b> in PRODUCT CONTENT, for example " + code(r"PRODUCT CONTENT\Jan Peeters")
            + ", containing " + code(r"Assets_downloads\Images") + ".",
            "<b>Excel</b>, for the list in step 2 and the report in step 3.",
            "<b>Internet</b>, only for downloading from links in step 2. Everything else works offline.",
        ]),

        ("h1", "3  Your folders"),
        ("p", "Everyone has the same folders in " + code(r"<your name>\Assets_downloads\Images") + ". "
              "If a folder is missing, the tool creates it."),
        ("table", [["Folder", "What for?"],
                   [code("0_Supplier_Downloads"), "Supplier files with their own names, and the list "
                    + code("Rename_list.xlsx") + ". After step 2, processed files move to " + code("DONE") + "."],
                   [code("2_Image_Downloads"), "Images with their SAP name, ready to convert."],
                   [code("1_Converted_images"), "The .jpg files of the current round, between step 3 and "
                    "step 4. You can still step in here before zipping."],
                   [code("3_ZIP_uploads_STEP"), "The zips to upload to STEP. Uploaded zips move to "
                    + code("DONE") + "."],
                   [code("4_Converted_Done"), "Backup of the original files after converting."],
                   [code("5_Uploaded"), "Archive of every .jpg that has been zipped."]], [50, 120]),
        ("p", "The numbering follows the original folder structure, not the order you work in: "
              "you work 0 → 2 → 1 → 3, and 4 and 5 are archives."),

        ("h1", "4  Starting for the first time"),
        ("steps", [
            f"Double-click {code(EXE)}.",
            "Windows may show a blue <b>\"Windows protected your PC\"</b> screen, because the program is not "
            "signed by a software publisher. Click <b>More info</b>, then <b>Run anyway</b>. If your laptop "
            "does not allow this, ask IT.",
            "At step 1, click <b>Browse…</b> and pick your person folder (e.g. " + code("Jan Peeters") + "). "
            "Picking its " + code("Images") + " folder works too.",
            "Below the folder you see how many images are waiting at each stage.",
        ]),
        ("pagebreak",),

        ("h1", "5  Working on your own hard drive (recommended)"),
        ("p", "Your person folder lives in Teams and is synced through OneDrive. That works, but everything "
              "the tool creates has to go to SharePoint as well: one round easily produces hundreds of MB of "
              "backups and zips. If you prefer to work locally, copy the program and your person folder to "
              "your hard drive."),
        ("h2", "Advantages"),
        ("bullets", [
            "<b>Faster.</b> Converting, backups and zips do not have to sync to SharePoint first.",
            "<b>No locked Excel list.</b> In a Teams folder Excel locks " + code("Rename_list.xlsx")
            + " completely while it is open. Locally this is much less of a problem.",
            "<b>No sync problems</b>, such as files that have not been downloaded yet, conflicts, or folders "
            "that turn read-only.",
            "<b>Works without a network.</b> Only downloading from links in step 2 needs internet.",
            "<b>The shared Teams space stays tidy</b>: no large backup zips from every round.",
        ]),
        ("h2", "Step-by-step"),
        ("steps", [
            "Open File Explorer, type " + code("%USERPROFILE%") + " in the address bar and press Enter. "
            "You are now in " + code(r"C:\Users\<your login>") + ".",
            "Create a new folder there called " + code("ImageConverter") + ". Do <b>not</b> use Documents or "
            "Desktop: on a Lyreco laptop those are synced to OneDrive as well.",
            "Go to " + code(TOOLS) + " and copy " + code(EXE) + " into " + code("ImageConverter") + ".",
            "Go to PRODUCT CONTENT and copy your <b>whole person folder</b> (e.g. " + code("Jan Peeters")
            + ") into " + code("ImageConverter") + ". Copy the whole folder, not just " + code("Images")
            + ": the zip files are named after your person folder.",
            "Start " + code(EXE) + " from " + code("ImageConverter") + ". The blue Windows screen may appear "
            "again: <b>More info</b> → <b>Run anyway</b>.",
            "<b>Important:</b> click <b>Browse…</b> and pick the person folder inside " + code("ImageConverter")
            + ". Otherwise the tool remembers your Teams folder and keeps working there.",
            "Check that the path at step 1 starts with " + code(r"C:\Users\<your login>\ImageConverter")
            + ". Done.",
        ]),
        ("p", "Your folders then look like this:"),
        ("tree", [(0, r"C:\Users\<your login>\ImageConverter"), (1, EXE), (1, "Jan Peeters"),
                  (2, "Assets_downloads"), (3, "Images"), (4, "0_Supplier_Downloads  …  5_Uploaded")]),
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
            "Click <b>Open list</b>. The tool creates " + code("Rename_list.xlsx") + " in "
            + code("0_Supplier_Downloads") + " (if it is not there yet) and opens it in Excel.",
            "Fill in one row per image. The <b>How to</b> tab has examples.",
            "Using supplier files instead of links? Click <b>Open supplier folder</b> and put them in "
            + code("0_Supplier_Downloads") + ".",
            "<b>Save the list and close it in Excel.</b>",
            "Click <b>Download & rename</b>. Every image lands in " + code("2_Image_Downloads")
            + " under its SAP name. The <b>Result</b> column says per row what happened.",
            "Empty the list before the next round.",
        ]),
        ("table", [["Source", "New name", "Result (filled in by the tool)"],
                   [code("https://www.safetyjogger.com/…/X0600-BLK-HR03.PNG"), code("23453113_d3"),
                    "OK"],
                   [code("https://zollwebstore.com/media/catalog/product/cache/…/8900-0807-01_full.jpg"),
                    code("13169385_d1.jpg"), "OK (original instead of cache)"],
                   [code("24-185_d0.jpg"), code("14731396.jpg"), "OK"],
                   [code("24-185_d0.jpg"), code("14731385.jpg"), "OK"]], [86, 32, 52]),
        ("p", "<b>Source</b> is a link (" + code("https://…") + ") or the name of a file in "
              + code("0_Supplier_Downloads") + ". <b>New name</b> is the SAP name: " + code("14731396")
              + " for the main image, " + code("14731396_d1") + ", " + code("_d2") + " … for the detail "
              "images. One source may be on several rows, for several SAP codes."),
        ("h2", "What the tool takes care of in step 2"),
        ("bullets", [
            "<b>The right extension.</b> The tool looks inside the file. A PNG you list as " + code(".jpg")
            + " becomes " + code(".png") + ", so step 3 converts it properly, with a white background. "
            "The extension you type in the list does not matter.",
            "<b>The largest version.</b> Links containing " + code("/media/catalog/product/cache/…")
            + " give a resized copy on many webshops. The tool fetches the original automatically, for "
            "example 1500 × 1000 px instead of 870 × 580 px.",
            "<b>Links with a question mark</b> (" + code("…PNG?nocache=175…") + ") can be pasted in full.",
            "<b>No image, no file.</b> If a link returns an error page or a PDF, nothing is put in "
            + code("2_Image_Downloads") + ".",
            "<b>Nothing is overwritten.</b> If a SAP name is already in " + code("2_Image_Downloads")
            + ", the row is skipped.",
            "Supplier files whose rows all succeeded move to " + code(r"0_Supplier_Downloads\DONE") + ".",
        ]),

        ("h2", "Step 3 · Convert images"),
        ("p", "Click <b>Convert images</b>. The tool reads .png, .webp, .avif, .tif/.tiff, .gif, .bmp, "
              ".heic/.heif and .jpg. Everything becomes a .jpg with a white background in "
              + code("1_Converted_images") + ". The originals move to " + code("4_Converted_Done")
              + " as a backup, and an Excel report is made. Click <b>Open report</b> to see it."),
        ("bullets", [
            "<b>Keep originals in 2_Image_Downloads</b>: converts, but leaves the originals where they are.",
            "Of an animated GIF or a multi-page TIFF only the first image is used.",
            "If two versions of the same name exist (e.g. " + code("123.jpg") + " and " + code("123.png")
            + "), the .jpg wins and the other is skipped.",
        ]),

        ("h2", "Step 4 · Make zip files"),
        ("p", "Click <b>Make zip files</b>. The .jpg files are bundled into zips of at most 400 in "
              + code("3_ZIP_uploads_STEP") + " and move to the archive " + code("5_Uploaded")
              + ". Click <b>Open zip folder</b> and upload the zips to STEP. <b>Delete old zip files "
              "first</b> removes zips from an earlier round that are still in the folder."),

        ("h2", "Step 5 · After uploading to STEP"),
        ("p", "Every zip still waiting has its own tick box. Tick the zips you have uploaded to STEP (or click "
              "<b>Tick all</b>) and click <b>Move ticked zips to DONE</b>. They move to "
              + code(r"3_ZIP_uploads_STEP\DONE") + ", so only zips that still need uploading remain."),
        ("h1", "7  The report and the Asset Guidelines"),
        ("p", "After step 3 there is a report " + code("SAP_code_report_<date_time>.xlsx") + " in your "
              + code("Images") + " folder. It covers the current round."),
        ("table", [["Sheet", "What is in it?"],
                   ["Overview", "Summary of the round, the total in 5_Uploaded and the number of problems."],
                   ["Warnings", "Every problem of the round: one row per file, one column per check, plus "
                    "missing images per SAP code."],
                   ["Matrix", "Per SAP code which images exist (main image, _d1, _d2 …), so you see at a "
                    "glance which one is missing."],
                   ["Guidelines", "Per image: size, dpi, colour, how much of the picture the product fills."],
                   ["SAP codes", "The list of unique SAP codes, ready to copy."],
                   ["Files", "All file names with their SAP code and variant."]], [32, 138]),
        ("p", "Every image is checked against the Lyreco Asset Guidelines. The tool changes nothing; "
              "it only reports:"),
        ("bullets", [
            "1500 to 3000 px on the longest side;",
            "at least 300 dpi (only when the file contains a dpi, otherwise \"unknown\");",
            "the product fills at least 90% of the picture (on a background that is not white: "
            "\"check by eye\");",
            "a real JPEG;",
            "a name like " + code("123456.jpg") + " or " + code("123456_d1.jpg") + ".",
        ]),
        ("tip", "Too small?", "Even a supplier's original can be smaller than 1500 px. Ask the supplier for a "
                              "larger image or look for another source."),

        ("h1", "8  Troubleshooting"),
        ("table", [["Message", "What to do"],
                   ["Rename_list.xlsx is open in Excel", "Save the list, close it in Excel and click "
                    "<b>Download & rename</b> again. Nothing has been changed."],
                   ["…the results are in Rename_list_result_….xlsx", "The list was opened while the tool was "
                    "working. The images were placed; the results are in that copy."],
                   ["Not found in 0_Supplier_Downloads", "The file is not in the folder, or its name is spelled "
                    "differently. Upper and lower case do not matter."],
                   ["Download failed: HTTP 404", "The link does not exist (any more). Copy it again from the "
                    "supplier's website."],
                   ["Download failed: HTTP 403", "The website refuses the download. Download the file with your "
                    "browser, put it in 0_Supplier_Downloads and use the file name as Source."],
                   ["Download failed: website not found", "Typo in the link, or no internet."],
                   ["Failed: not an image", "The link returns something else, such as a web page or a PDF. "
                    "Open the link in your browser and copy the address of the image itself "
                    "(right-click → Copy image address)."],
                   ["Skipped: … already exists", "That SAP name is already in 2_Image_Downloads. To replace it, "
                    "delete the old file first."],
                   ["Failed: … already comes from …", "Two different sources get the same SAP name. Change one "
                    "of the two names."],
                   ["\"Windows protected your PC\"", "More info → Run anyway. If that is not allowed, ask IT."],
                   ["The tool opens the wrong folder", "Click Browse… and pick the right person folder."],
                   ["A file cannot be converted", "It stays in 2_Image_Downloads. The messages at the bottom "
                    "of the window say why."]], [58, 112]),

        ("h1", "9  Good to know"),
        ("bullets", [
            "The tool only works inside the folder you choose. It never touches anyone else's files.",
            "Nothing is deleted without a backup: originals go to " + code("4_Converted_Done")
            + ", and a backup zip of " + code("2_Image_Downloads") + " is made before every conversion.",
            "All messages appear at the bottom of the window, under <b>Messages</b>. Red is an error, "
            "orange a warning.",
            "The tool remembers your last folder in your own Windows profile, not next to the program. "
            "So everyone can use the same exe from " + code("___TOOLS") + ".",
        ]),
    ],
}

build(OUT / "Handleiding_Image_Converter_for_STEP_NL.pdf", NL)
build(OUT / "Manual_Image_Converter_for_STEP_EN.pdf", EN)
print(f"Manual {V} written to {OUT}")
