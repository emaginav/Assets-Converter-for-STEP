r"""
Makes the screenshots for the manual and the presentation from a real round
in a demo person folder, 'Jan Peeters', made in a work folder and removed
afterwards, so no real names or folders end up in them.

    py manual\make_screenshots.py [work folder]

Without a work folder it uses the temp folder. Explorer must be able to see
it: on a subst drive Explorer opens Documents instead, and the script stops.

Needs a Python with pywin32 (the system one has it; the build venv does not)
and Excel. The tool, Excel and Explorer appear on screen for a moment: do not
touch the mouse or keyboard until it says it is done. Writes manual\app.png
and manual\shots\*.png; run make_manual.bat and make_presentation_pptx.py
afterwards.

The window shows a made-up C:\Users\jpeeters\... path, as app.png always did.
Of Explorer only the file list is kept: its title and address bar show the
real path, with the user's name in it.
"""
import ctypes
import ctypes.wintypes
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
ctypes.windll.shcore.SetProcessDpiAwareness(1)   # before Tk: pixels as the screen has them

import win32api  # noqa: E402
import win32com.client  # noqa: E402
import win32con  # noqa: E402
import win32gui  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from PIL import Image, ImageGrab  # noqa: E402

import app  # noqa: E402
import cleanup  # noqa: E402
import folders as fl  # noqa: E402
import supplier_files as sf  # noqa: E402
import supplier_pdfs as sp  # noqa: E402
from sap_code_report import latest_report  # noqa: E402
from zip_batches import batch_zip_files, batch_zip_pdfs  # noqa: E402

OUT = HERE / "shots"
FAKE_PATH = r"C:\Users\jpeeters\AssetsConverter\Jan Peeters\Assets_downloads\Images"


# ───────────────────────────────────────────────────────────── grabbing

def frame_rect(hwnd):
    """The visible window, without the invisible resize border Windows 10
    and 11 put around it (GetWindowRect includes it)."""
    rect = ctypes.wintypes.RECT()
    ctypes.windll.dwmapi.DwmGetWindowAttribute(hwnd, 9, ctypes.byref(rect), ctypes.sizeof(rect))
    return rect.left, rect.top, rect.right, rect.bottom


def to_front(hwnd):
    """Brings a window in front of everything. Windows refuses
    SetForegroundWindow now and then to a program that is not in front
    itself; a press of Alt and a moment of always-on-top get round that."""
    try:
        win32gui.SetForegroundWindow(hwnd)
    except win32gui.error:
        win32api.keybd_event(win32con.VK_MENU, 0, 0, 0)
        win32api.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)
        try:
            win32gui.SetForegroundWindow(hwnd)
        except win32gui.error:
            pass
    flags = win32con.SWP_NOMOVE | win32con.SWP_NOSIZE
    win32gui.SetWindowPos(hwnd, win32con.HWND_TOPMOST, 0, 0, 0, 0, flags)
    win32gui.SetWindowPos(hwnd, win32con.HWND_NOTOPMOST, 0, 0, 0, 0, flags)


def grab(box, name):
    ImageGrab.grab(box, all_screens=True).save(OUT / name)
    print("  ", name)


def grab_widget(widget, name, pad=0):
    widget.update()
    x, y = widget.winfo_rootx(), widget.winfo_rooty()
    grab((x - pad, y - pad, x + widget.winfo_width() + pad, y + widget.winfo_height() + pad), name)


def find_window(title, cls=None, timeout=20):
    end = time.time() + timeout
    while time.time() < end:
        hwnd = win32gui.FindWindow(cls, title)
        if hwnd:
            return hwnd
        time.sleep(0.2)
    raise RuntimeError(f"no window {title!r}")


def grab_dialog(name, button):
    """In a thread of its own, because the dialog blocks Tk: waits for the
    tool's message box, grabs it and presses `button` (IDOK, IDNO...)."""
    def run():
        hwnd = find_window(app.APP_NAME, "#32770")
        time.sleep(0.8)
        grab(frame_rect(hwnd), name)
        win32gui.PostMessage(hwnd, win32con.WM_COMMAND, button, 0)
    t = threading.Thread(target=run, daemon=True)
    t.start()
    return t


# ───────────────────────────────────────────────────────────── demo round

def png(path, size, fill, dpi):
    """A white picture with a 'product' filling `fill` of it. The product is
    noise rather than one colour, so the .jpg and the zips get a size like a
    real photo's instead of "0.0 MB" in step 5."""
    img = Image.new("RGB", (size, size), "white")
    m = int(size * (1 - fill) / 2)
    noise = Image.effect_noise((size - 2 * m, size - 2 * m), 60).convert("RGB")
    product = Image.blend(Image.new("RGB", noise.size, (45, 46, 135)), noise, 0.35)
    img.paste(product, (m, m))
    img.save(path, dpi=(dpi, dpi))


def demo_folder(root):
    f = fl.Folders(root / "Jan Peeters" / "Assets_downloads" / "Images")
    f.create_missing()
    # Every person's PDF folder has all types and languages already.
    for folder in sf.PDF_FOLDERS.values():
        for lang in ("EN", "FR", "NL"):
            (f.pdfs / folder / lang).mkdir(parents=True, exist_ok=True)
    png(f.supplier / "115699-545_f545_front_01.png", 1200, 0.9, 72)
    png(f.supplier / "115699-545_f545_back_01.png", 2000, 0.6, 300)
    png(f.supplier / "24-185_d0.png", 1800, 0.95, 300)
    (f.supplier / "V20-WINX.jpg").write_bytes(b"<html>Access denied</html>")
    for name in ("TS_Fristads_NL.pdf", "TS_Fristads_FR.pdf", "SDS_7304303.pdf"):
        # The size of a real data sheet, for Explorer and the zip in step 5.
        (f.supplier / name).write_bytes(b"%PDF-1.4\n%" + os.urandom(900 * 1024) + b"\n%%EOF\n")

    sf.make_template(f)
    wb = load_workbook(sf.list_path(f))
    images = [("20570139", "PG_23029680", 0, "115699-545_f545_front_01.png"),
              ("20570139", "PG_23029680", 1, "115699-545_f545_back_01.png"),
              ("20570128", "PG_23029680"), ("20570117", "PG_23029680"),
              ("14731396", "", 0, "24-185_d0.png"),
              ("7304303", "", 0, "V20-WINX.jpg")]
    pdfs = [("20570139", "PG_23029680", "TS", "NLBX", 2026, 10, 21, "TS_Fristads_NL.pdf"),
            ("20570128", "PG_23029680"), ("20570117", "PG_23029680"),
            ("20570139", "PG_23029680", "TS", "FRBX", 2026, 10, 21, "TS_Fristads_FR.pdf"),
            ("20570128", "PG_23029680"), ("20570117", "PG_23029680"),
            ("7304303", "", "SDS", "NLBX", 2026, 10, 21, "SDS_7304303.pdf")]
    for sheet, rows in ((sf.IMAGES_SHEET, images), (sf.PDF_SHEET, pdfs)):
        for r, row in enumerate(rows, start=2):
            for c, value in enumerate(row, start=1):
                wb[sheet].cell(row=r, column=c, value=None if value == "" else value)
    wb.save(sf.list_path(f))
    return f


# ───────────────────────────────────────────────────────────── outside apps

def excel_shot(path, sheet, name, widths, rows):
    """The first `rows` rows of `sheet` as Excel draws them, gridlines and
    colours included, copied by Excel itself as a picture. Cropping a screen
    grab does not work: Excel reports the cells' screen position on another
    scale than the screen has at 125%. Wide columns of the list are made
    narrower first (not saved)."""
    xl = win32com.client.DispatchEx("Excel.Application")
    try:
        xl.Visible = True
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(str(path), ReadOnly=True)
        ws = wb.Worksheets(sheet)
        ws.Activate()
        for col, width in widths.items():
            ws.Columns(col).ColumnWidth = width
        xl.Calculate()                   # the DOC name formulas of the PDF sheet
        shown = ws.Range(ws.Cells(1, 1), ws.Cells(rows, ws.UsedRange.Columns.Count))
        shown.CopyPicture(1, 2)          # as on screen, as a bitmap
        time.sleep(0.5)
        img = ImageGrab.grabclipboard()
        if img is None:
            raise RuntimeError("Excel put no picture on the clipboard")
        img.save(OUT / name)
        print("  ", name)
        wb.Close(False)
    finally:
        xl.Quit()


def explorer_windows():
    found = set()
    win32gui.EnumWindows(lambda h, _: found.add(h) if win32gui.GetClassName(h) == "CabinetWClass"
                         else None, None)
    return found


def explorer_shot(folder, name):
    """A NEW Explorer window on `folder` only. Without /n, Windows 11 opens
    the folder as a tab in a window that is already open, whose other tabs
    are the user's own folders, with colleagues' names in them. The title
    is the folder's name or its full path, depending on a setting, followed
    by ' - Verkenner' or ' - File Explorer'; a window with more tabs says so
    in its title and is refused."""
    before = explorer_windows()
    # As one string: Explorer wants /n,"C:\a b", and a list argument would be
    # quoted whole ("/n,C:\a b"), which it does not understand, opening
    # Documents instead.
    subprocess.Popen(f'explorer.exe /n,"{folder}"')
    end, hwnd = time.time() + 20, None
    while hwnd is None and time.time() < end:
        time.sleep(0.3)
        for h in explorer_windows() - before:
            title = win32gui.GetWindowText(h).rsplit(" - ", 1)[0].lower()
            if title in (folder.name.lower(), str(folder).lower()):
                hwnd = h
    if hwnd is None:
        # Explorer did not see the folder and opened something else: close
        # what this call opened, never one of the user's own windows.
        for h in explorer_windows() - before:
            win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
        raise RuntimeError(f"Explorer cannot see {folder}; pass another work folder")
    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    win32gui.MoveWindow(hwnd, 0, 0, 1350, 330, True)
    to_front(hwnd)
    time.sleep(2)
    # Only the file list: the title and address bar show the full path.
    views = []
    win32gui.EnumChildWindows(hwnd, lambda h, _: views.append(h) if (
        win32gui.GetClassName(h) == "SHELLDLL_DefView" and win32gui.IsWindowVisible(h)) else None, None)
    grab(win32gui.GetWindowRect(views[0]), name)
    win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)


# ───────────────────────────────────────────────────────────── the run

def main():
    OUT.mkdir(exist_ok=True)
    app.save_settings = lambda settings: None      # keep the user's own last folder
    # The long name: %TEMP% is often C:\Users\ABCDEF~1\..., which does not
    # match Explorer's title, which explorer_shot compares with.
    work = Path(win32api.GetLongPathName(tempfile.mkdtemp(
        prefix="ImageConverterShots_", dir=sys.argv[1] if len(sys.argv) > 1 else None)))
    try:
        run(work)
    finally:
        shutil.rmtree(work, ignore_errors=True)
    print("done")


class _RightAway:
    """Stands in for threading.Thread in the tool: the work runs at once, in
    this thread. The tool's worker reports back with after(), which Tk only
    allows from another thread while mainloop() runs, and this script drives
    the window with update() instead."""

    def __init__(self, target, daemon=None):
        self.target = target

    def start(self):
        self.target()


def run(root):
    app.threading = type("threading", (), {"Thread": _RightAway})
    f = demo_folder(root)
    a = app.App()
    a._use_images_dir(f.images)
    a.folder_text.set(FAKE_PATH)
    s = a.scale
    a.geometry(f"{int(900 * s)}x{min(int(900 * s), a.winfo_screenheight() - int(90 * s))}+0+0")
    a.attributes("-topmost", True)
    canvas = a.step_titles["1"][0].master.master.master.master

    def card_of(step):
        return a.step_titles[step][0].master.master

    def show(widget):
        a.update()
        inner = widget.master
        canvas.yview_moveto(max(0, widget.winfo_y() - 10) / inner.winfo_reqheight())
        a.update()

    def settle(ms=600):
        end = time.time() + ms / 1000
        while time.time() < end:
            a.update()
            time.sleep(0.05)

    def wait_idle():
        while a.busy:
            settle(200)
        settle(400)

    def clear():
        while not a.messages.empty():
            a.messages.get_nowait()
        a.clear_log()

    clear()
    a._step_done("1")
    settle()

    # Step 2: images and documents, as a person would run them.
    a.log("── Download & rename")
    stats = sf.prepare(f, log=a.log)
    a._step_done("2", partial=a._outcome(stats["ok"] + stats["skipped"], len(stats["failed"])))
    a.log("")
    a.log("── Download PDFs for STEP upload")
    sp.prepare_pdfs(f, log=a.log)
    a._refresh()
    settle(1000)
    show(card_of("1"))
    grab((a.winfo_rootx(), a.winfo_rooty(), a.winfo_rootx() + a.winfo_width(),
          a.winfo_rooty() + a.winfo_height()), "../app.png")
    grab_widget(card_of("2"), "step2.png")

    a.attributes("-topmost", False)
    explorer_shot(f.pdfs / "Technical Sheet" / "NL", "explorer_pdf.png")
    excel_shot(sf.list_path(f), sf.IMAGES_SHEET, "excel_images.png", {"D": 30, "E": 10, "F": 78}, 7)
    excel_shot(sf.list_path(f), sf.PDF_SHEET, "excel_pdf.png",
               {"H": 19, "I": 33, "J": 57}, 8)
    a.attributes("-topmost", True)

    # Step 3 through its own button: the messages and the closing message box.
    clear()
    dialog = grab_dialog("convert_info.png", win32con.IDOK)
    a.convert()
    # Tk must keep running: the message box comes from the worker through it.
    while dialog.is_alive():
        settle(200)
    wait_idle()
    grab_widget(a.log_box, "messages.png")
    a.attributes("-topmost", False)
    # Narrow where the demo has nothing to say, or the picture is 2000 px wide.
    excel_shot(latest_report(f), "Warnings", "excel_warnings.png",
               {"C": 18, "D": 25, "E": 17, "F": 11, "G": 12, "H": 17, "I": 20}, 7)
    a.attributes("-topmost", True)

    # Step 4 and the PDF zips; an older uploaded zip so DONE is not empty.
    batch_zip_files(f, log=a.log)
    batch_zip_pdfs(f, log=a.log)
    f.zips_done.mkdir(exist_ok=True)
    (f.zips_done / "Converted_images_Jan_Peeters_part1_of_1_2026-12-02_143005.zip").write_bytes(os.urandom(3 * 1024 * 1024))
    a._refresh()
    for name, var in a.zip_vars.items():
        var.set(name.startswith("Converted_images"))
    settle()
    step5 = a.zip_list.master
    show(step5)
    grab_widget(step5, "step5.png")

    a.attributes("-topmost", False)
    explorer_shot(f.pdf_zips, "explorer_zip.png")
    a.attributes("-topmost", True)

    # Clean up: two folders ticked, then the question, answered with No.
    clean = next(iter(a.clean_checks.values()))[0].master
    a.clean_vars["converted_done"].set(True)
    a.clean_vars["uploaded"].set(True)
    show(clean)
    grab_widget(clean, "cleanup.png")
    dialog = grab_dialog("cleanup_confirm.png", win32con.IDNO)
    a.empty_folders(cleanup.IMAGES, "Images")
    dialog.join(30)
    a.destroy()


if __name__ == "__main__":
    main()
