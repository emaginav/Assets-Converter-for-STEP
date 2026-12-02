"""
Assets Converter for STEP: a small window around the image workflow, for
people who should not need a terminal or Python.

Pick your folder, then click through the steps:
  1. Choose your folder
  2. Download & rename   (supplier_files)
  3. Convert images      (image_convert + sap_code_report)
  4. Make zip files      (zip_batches)
  5. After uploading     (move the zips to DONE)
  Clean up                (empty backup and DONE folders, when the user decides)

The work itself runs in a background thread, so the window stays responsive
and messages appear as they happen. Every message goes through a queue that
the Tk main loop empties: Tk is not thread-safe, and touching a widget from
the worker thread crashes at random rather than every time.
"""

import json
import os
import queue
import sys
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import asset_guidelines as ag
import cleanup
import folders as fl
import supplier_files as sf
import supplier_pdfs as sp
from image_convert import (AVIF_SUPPORTED, HEIC_SUPPORTED, IMAGE_EXTS, convert_images,
                           load_variants)
from lyreco_theme import COLORS, resolve_fonts
from sap_code_report import create_report, latest_report
from version import APP_NAME, APP_VERSION
from zip_batches import batch_zip_files, batch_zip_pdfs, move_zips_to_done, waiting_zips


# ─────────────────────────────────────────────────────────────────────
# Per-user settings
#
# In the Windows profile, not next to the program: the exe may sit on a
# shared folder, and one person's last folder is meaningless to the next.
# ─────────────────────────────────────────────────────────────────────

def _settings_path():
    base = os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / "ImageConverterSTEP" / "settings.json"


def load_settings():
    try:
        return json.loads(_settings_path().read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_settings(settings):
    try:
        path = _settings_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(settings, indent=2), encoding="utf-8")
    except Exception:
        pass  # forgetting the last folder is not worth an error message


def logo_path():
    """The header logo. In the exe it sits in PyInstaller's unpack folder
    (see the spec's datas), which only the self-test of the built exe can
    check."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / "assets" / "lyreco_logo_negative.png"


def open_in_explorer(path):
    if sys.platform == "win32":
        os.startfile(str(path))
    elif sys.platform == "darwin":
        import subprocess
        subprocess.run(["open", str(path)], check=False)
    else:
        import subprocess
        subprocess.run(["xdg-open", str(path)], check=False)


# ─────────────────────────────────────────────────────────────────────
# The window
# ─────────────────────────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME} {APP_VERSION}")
        self.configure(bg=COLORS["bg"])

        # Sizes are in physical pixels once the process is DPI-aware (see
        # main()), so a fixed 880x760 shows up cut off on a laptop at 150%.
        # Scale by the screen's DPI, and never beyond the screen itself.
        self.scale = max(1.0, self.winfo_fpixels("1i") / 96)
        # The height leaves room for the title bar and the taskbar, which
        # winfo_screenheight() does not subtract.
        width = min(int(900 * self.scale), self.winfo_screenwidth() - 40)
        height = min(int(960 * self.scale), self.winfo_screenheight() - int(140 * self.scale))
        x = max(0, (self.winfo_screenwidth() - width) // 2)
        self.minsize(int(720 * self.scale), int(560 * self.scale))
        self.geometry(f"{width}x{height}+{x}+{int(10 * self.scale)}")

        self.font, self.mono = resolve_fonts(self)
        self.settings = load_settings()
        self.folders = None
        self.busy = False
        self.messages = queue.Queue()
        self.action_buttons = []
        self.step_titles = {}  # step number -> (label, its text)

        self.keep_originals = tk.BooleanVar(value=False)
        self.clean_zips = tk.BooleanVar(value=False)
        # "step" (full STEP name) or "rpa" (SAP code only, for the robot that
        # picks the files up from SharePoint). Remembered: a person works
        # one way or the other, not both in turn.
        self.pdf_naming = tk.StringVar(value="rpa" if self.settings.get("pdf_naming") == "rpa"
                                       else "step")
        self.folder_text = tk.StringVar(value="No folder chosen yet")
        self.status_text = tk.StringVar(value="")

        self._styles()
        self._build()
        self.after(100, self._drain_messages)

        last = self.settings.get("last_folder")
        if last and fl.find_images_dir(last):
            self._use_images_dir(fl.find_images_dir(last))
        else:
            self._refresh()

        if not AVIF_SUPPORTED:
            self.log("WARNING: this machine cannot read .avif files; they will be reported as errors.")
        if not HEIC_SUPPORTED:
            self.log("WARNING: this machine cannot read .heic files; they will be reported as errors.")

    # ── look ──────────────────────────────────────────────────────────

    def _styles(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        f, c = self.font, COLORS
        s.configure(".", font=(f, 10), background=c["bg"], foreground=c["text"])
        s.configure("Card.TFrame", background=c["surface"], relief="solid",
                    borderwidth=1, bordercolor=c["border"])
        s.configure("Card.TLabel", background=c["surface"], foreground=c["text"])
        s.configure("Step.TLabel", background=c["surface"], foreground=c["primary"],
                    font=(f, 12, "bold"))
        s.configure("StepDone.TLabel", background=c["surface"], foreground=c["success"],
                    font=(f, 12, "bold"))
        s.configure("StepPartial.TLabel", background=c["surface"], foreground=c["warning_text"],
                    font=(f, 12, "bold"))
        s.configure("Muted.TLabel", background=c["surface"], foreground=c["muted"],
                    font=(f, 9))
        s.configure("Status.TLabel", background=c["surface"], foreground=c["ink"],
                    font=(f, 10, "bold"))
        # clam draws a tiny 9px box by default; at 150% scaling that is hard to
        # hit with a mouse, and ticking zips is something people do per file.
        s.configure("Card.TCheckbutton", background=c["surface"], foreground=c["text"],
                    indicatorsize=int(14 * self.scale), indicatorbackground=c["surface"],
                    indicatorforeground=c["primary"], upperbordercolor=c["primary_muted"],
                    lowerbordercolor=c["primary_muted"])
        s.map("Card.TCheckbutton", background=[("active", c["surface"])],
              indicatorbackground=[("disabled", c["bg"])])
        s.configure("Card.TRadiobutton", background=c["surface"], foreground=c["text"],
                    indicatorsize=int(14 * self.scale), indicatorbackground=c["surface"],
                    indicatorforeground=c["primary"], upperbordercolor=c["primary_muted"],
                    lowerbordercolor=c["primary_muted"])
        s.map("Card.TRadiobutton", background=[("active", c["surface"])],
              indicatorbackground=[("disabled", c["bg"])])

        s.configure("Primary.TButton", background=c["primary"], foreground="white",
                    font=(f, 10, "bold"), padding=(16, 8), borderwidth=0)
        s.map("Primary.TButton",
              background=[("disabled", c["primary_muted"]), ("active", c["primary_hover"])],
              foreground=[("disabled", "white")])
        s.configure("TButton", background=c["primary_soft"], foreground=c["primary"],
                    padding=(12, 6), borderwidth=0)
        s.map("TButton",
              background=[("disabled", c["bg"]), ("active", c["primary_muted"])],
              foreground=[("disabled", c["primary_muted"])])

    @staticmethod
    def _logo(height):
        """The white Lyreco logo at `height` pixels, or None when the file is
        missing: the window works without it."""
        try:
            from PIL import Image, ImageTk
            img = Image.open(logo_path())
            width = round(img.width * height / img.height)
            return ImageTk.PhotoImage(img.resize((width, height), Image.LANCZOS))
        except Exception:
            return None

    def _card(self, parent, step, title, hint=None):
        card = ttk.Frame(parent, style="Card.TFrame", padding=(16, 12))
        card.pack(fill="x", pady=(0, 10))
        head = ttk.Frame(card, style="Card.TFrame", padding=0)
        head.configure(borderwidth=0)
        head.pack(fill="x")
        text = f"{step}  {title}" if step else title
        label = ttk.Label(head, text=text, style="Step.TLabel")
        label.pack(side="left")
        if step:
            self.step_titles[step] = (label, text)
        if hint:
            label = ttk.Label(card, text=hint, style="Muted.TLabel", justify="left")
            label.pack(anchor="w", fill="x", pady=(2, 8))
            # Wrap at whatever width the card has now, so the hint never runs
            # past the card's edge when the window is narrower or scaled.
            label.bind("<Configure>", lambda e: e.widget.configure(wraplength=e.width - 4))
        row = ttk.Frame(card, style="Card.TFrame", padding=0)
        row.configure(borderwidth=0)
        row.pack(fill="x")
        return row

    def _button(self, parent, text, command, primary=False):
        b = ttk.Button(parent, text=text, command=command,
                       style="Primary.TButton" if primary else "TButton")
        b.pack(side="left", padx=(0, 8))
        self.action_buttons.append(b)
        return b

    def _scroll_area(self, parent):
        """A frame that fills the free space and scrolls vertically when its
        contents are taller than that space. The scrollbar only shows then."""
        c = COLORS
        outer = tk.Frame(parent, bg=c["bg"])
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=c["bg"], highlightthickness=0, borderwidth=0,
                           height=1, yscrollincrement=int(20 * self.scale))
        bar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=bar.set)
        canvas.pack(side="left", fill="both", expand=True)
        inner = tk.Frame(canvas, bg=c["bg"])
        window = canvas.create_window(0, 0, window=inner, anchor="nw")

        def fits():
            return inner.winfo_reqheight() <= canvas.winfo_height()

        def update(_event=None):
            canvas.configure(scrollregion=(0, 0, canvas.winfo_width(), inner.winfo_reqheight()))
            if fits():
                if bar.winfo_manager():
                    bar.pack_forget()
                canvas.yview_moveto(0)
            elif not bar.winfo_manager():
                bar.pack(side="right", fill="y", padx=(6, 0), before=canvas)

        def resize(event):
            canvas.itemconfigure(window, width=event.width)
            update()

        def wheel(event):
            # bind_all, so the wheel works over any card; only when the
            # pointer is above the steps, not above the messages.
            over = self.winfo_containing(event.x_root, event.y_root)
            if over is None or not str(over).startswith(str(canvas)) or fits():
                return
            canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")

        canvas.bind("<Configure>", resize)
        inner.bind("<Configure>", update)
        self.bind_all("<MouseWheel>", wheel, add="+")
        return inner

    def _build(self):
        c = COLORS
        header = tk.Frame(self, bg=c["primary"])
        header.pack(fill="x")
        tk.Frame(header, bg=c["accent2"], height=4).pack(fill="x", side="bottom")
        # Logo left, version right, the name centred between them: a grid,
        # because pack would centre the name in what is left after the logo.
        bar = tk.Frame(header, bg=c["primary"])
        bar.pack(fill="x", padx=20, pady=10)
        bar.columnconfigure(1, weight=1)
        self.logo_image = self._logo(int(34 * self.scale))
        if self.logo_image:
            tk.Label(bar, image=self.logo_image, bg=c["primary"]).grid(row=0, column=0, sticky="w")
        tk.Label(bar, text=APP_NAME, bg=c["primary"], fg="white",
                 font=(self.font, 16, "bold")).grid(row=0, column=1)
        tk.Label(bar, text=f"version {APP_VERSION}", bg=c["primary"], fg=c["primary_muted"],
                 font=(self.font, 9)).grid(row=0, column=2, sticky="e")

        body = tk.Frame(self, bg=c["bg"])
        body.pack(fill="both", expand=True, padx=20, pady=16)

        # The messages keep their place at the bottom; the steps above them
        # scroll once the screen is too short for all five. Without that, Tk
        # silently cuts off whatever was packed last, such as step 5's buttons.
        log_area = tk.Frame(body, bg=c["bg"])
        log_area.pack(side="bottom", fill="x")
        steps = self._scroll_area(body)

        # 1. folder
        row = self._card(steps, "1", "Choose your folder",
                         "Your own person folder (e.g. 'Jan Peeters') or its Images folder.")
        entry = tk.Entry(row, textvariable=self.folder_text, state="readonly",
                         readonlybackground=c["input_bg"], fg=c["text"], relief="flat",
                         font=(self.font, 10), highlightthickness=1,
                         highlightbackground=c["border"])
        entry.pack(side="left", fill="x", expand=True, ipady=6, padx=(0, 8))
        self._button(row, "Browse…", self.choose_folder)
        self._button(row, "Open folder", self.open_images)
        status = self.nametowidget(row.winfo_parent())
        ttk.Label(status, textvariable=self.status_text, style="Status.TLabel").pack(
            anchor="w", pady=(10, 0))

        # 2. download & rename
        row = self._card(steps, "2", "Download & rename supplier images",
                         "Fill in the Images sheet of the list in 0_Supplier_Downloads: per row a "
                         "web address or a supplier file name, and the SAP name it should get. The "
                         "images land in 2_Image_Downloads with their SAP name and their real "
                         "extension (a .png stays .png). Pictures you already have under another name "
                         "can be in 0_Supplier_Downloads or 2_Image_Downloads: put their file name "
                         "in Source. Skip this step if your images already have SAP names. Documents go on the PDF sheet and land in the PDF folder "
                         "next to Images, e.g. SDS_NLBX_14731396_2026-10-21.pdf for STEP, or "
                         "14731396.pdf for the RPA transfer to SharePoint. 'Make PDF zips' "
                         "bundles all STEP-named PDFs into PDF\\ZIP, at most 400 per zip, and moves "
                         "them to the DONE folder next to them.")
        self._button(row, "Download & rename", self.download_rename, primary=True)
        self._button(row, "Open list", self.open_list)
        self._button(row, "Archive list", self.archive_list)
        self._button(row, "Open supplier folder", self.open_supplier)
        # A row of its own: PDFs are a separate job, done when a supplier sends
        # documents, and five buttons on one row do not fit a narrow window.
        pdf_row = ttk.Frame(self.nametowidget(row.winfo_parent()), style="Card.TFrame", padding=0)
        pdf_row.configure(borderwidth=0)
        pdf_row.pack(fill="x", pady=(8, 0))
        self._button(pdf_row, "Download PDFs", self.download_pdfs)
        # Only for STEP names; _set_buttons greys it out for RPA transfer.
        self.pdf_zip_button = self._button(pdf_row, "Make PDF zips", self.make_pdf_zips)
        self._button(pdf_row, "Open PDF folder", self.open_pdfs)
        naming_row = ttk.Frame(self.nametowidget(row.winfo_parent()), style="Card.TFrame", padding=0)
        naming_row.configure(borderwidth=0)
        naming_row.pack(fill="x", pady=(6, 0))
        ttk.Label(naming_row, text="PDF names for:", style="Card.TLabel").pack(side="left")
        for value, text in [("step", "STEP upload (SDS_NLBX_14731396_2026-10-21.pdf)"),
                            ("rpa", "RPA transfer (14731396.pdf)")]:
            rb = ttk.Radiobutton(naming_row, text=text, value=value, variable=self.pdf_naming,
                                 command=self._save_pdf_naming, style="Card.TRadiobutton")
            rb.pack(side="left", padx=(8, 0))
            self.action_buttons.append(rb)

        # 3. convert
        row = self._card(steps, "3", "Convert images",
                         "Put the downloaded images in 2_Image_Downloads first (.png, .webp, "
                         ".avif, .tif, .gif, .bmp, .heic, .psd or .jpg). Everything is "
                         "converted to .jpg with a white background, then checked against the "
                         "Lyreco Asset Guidelines. An Excel report shows "
                         "which images are missing per SAP code, with notes on the guidelines (for "
                         "information only: nothing is held back).")
        self._button(row, "Convert images", self.convert, primary=True)
        self._button(row, "Open report", self.open_report)
        ttk.Checkbutton(row, text="Keep originals in 2_Image_Downloads",
                        variable=self.keep_originals, style="Card.TCheckbutton").pack(
            side="left", padx=(8, 0))

        # 4. zip
        row = self._card(steps, "4", "Make zip files for STEP",
                         "Bundles the converted images into zip files of max 400, "
                         "ready to upload to STEP.")
        self._button(row, "Make zip files", self.make_zips, primary=True)
        self._button(row, "Open zip folder", self.open_zips)
        ttk.Checkbutton(row, text="Delete old zip files first",
                        variable=self.clean_zips, style="Card.TCheckbutton").pack(
            side="left", padx=(8, 0))

        # 5. after upload
        row = self._card(steps, "5", "After uploading to STEP",
                         "Tick the zip files you have uploaded, images and PDFs. They move to the "
                         "DONE folder next to them (3_ZIP_uploads_STEP\\DONE or PDF\\ZIP\\DONE), "
                         "so only zips that still need uploading remain.")
        # One checkbox per waiting zip, rebuilt by _refresh(). Parts of one
        # round are often uploaded at different moments, hence per zip.
        self.zip_list = tk.Frame(self.nametowidget(row.winfo_parent()), bg=c["surface"])
        self.zip_list.pack(fill="x", pady=(0, 8), before=row)
        self.zip_vars = {}
        self.zip_checks = []
        self._button(row, "Move ticked zips to DONE", self.zips_done)
        self._button(row, "Tick all", lambda: self._tick_all(True))
        self._button(row, "Untick all", lambda: self._tick_all(False))

        # Clean up: no number, it is not part of a round. Done now and then,
        # when the user decides the backups may go.
        row = self._card(steps, None, "Clean up",
                         "Tick the folders you no longer need and click 'Empty ticked …' to free "
                         "space. Images and PDFs are cleaned up separately. Everything in a ticked "
                         "folder is deleted for good; the folders themselves stay.")
        card = self.nametowidget(row.winfo_parent())
        self.clean_vars, self.clean_checks = {}, {}
        for group, title, button in [(cleanup.IMAGES, "Images", "Empty ticked image folders"),
                                     (cleanup.PDFS, "PDF", "Empty ticked PDF folders")]:
            tk.Label(card, text=title, bg=c["surface"], fg=c["primary"],
                     font=(self.font, 10, "bold")).pack(anchor="w", pady=(4, 0), before=row)
            for key, _, label in (t for t in cleanup.LABELS if t[1] == group):
                self.clean_vars[key] = tk.BooleanVar(value=False)
                cb = ttk.Checkbutton(card, text=label, variable=self.clean_vars[key],
                                     style="Card.TCheckbutton")
                cb.pack(anchor="w", pady=1, before=row)
                self.clean_checks[key] = (cb, label)
                self.action_buttons.append(cb)
            buttons = ttk.Frame(card, style="Card.TFrame", padding=0)
            buttons.configure(borderwidth=0)
            buttons.pack(fill="x", pady=(4, 6), before=row)
            self._button(buttons, button, lambda g=group, t=title: self.empty_folders(g, t))

        # log
        log_head = tk.Frame(log_area, bg=c["bg"])
        log_head.pack(fill="x", pady=(4, 4))
        tk.Label(log_head, text="Messages", bg=c["bg"], fg=c["muted"],
                 font=(self.font, 9, "bold")).pack(side="left")
        ttk.Button(log_head, text="Clear", command=self.clear_log).pack(side="right")

        self.log_box = ScrolledText(log_area, height=9, wrap="word", state="disabled",
                                    font=(self.mono, 9), bg=c["input_bg"], fg=c["text"],
                                    relief="flat", highlightthickness=1,
                                    highlightbackground=c["border"])
        self.log_box.pack(fill="x")
        self.log_box.tag_configure("error", foreground=c["danger"])
        self.log_box.tag_configure("warn", foreground=c["warning_text"])
        self.log_box.tag_configure("ok", foreground=c["success"])
        self.log_box.tag_configure("head", foreground=c["primary"],
                                   font=(self.mono, 9, "bold"))

    # ── messages ──────────────────────────────────────────────────────

    def log(self, text):
        """Safe to call from any thread."""
        self.messages.put(str(text))

    def _drain_messages(self):
        try:
            while True:
                line = self.messages.get_nowait()
                tag = None
                upper = line.lstrip().upper()
                if upper.startswith("ERROR"):
                    tag = "error"
                elif upper.startswith(("WARNING", "NOTE", "DUPLICATE")):
                    tag = "warn"
                elif upper.startswith(("DONE", "REPORT:", "CREATED")):
                    tag = "ok"
                elif line.startswith("──"):
                    tag = "head"
                self.log_box.configure(state="normal")
                self.log_box.insert("end", line + "\n", tag)
                self.log_box.see("end")
                self.log_box.configure(state="disabled")
        except queue.Empty:
            pass
        self.after(100, self._drain_messages)

    def clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    # ── folder ────────────────────────────────────────────────────────

    def choose_folder(self):
        start = self.settings.get("last_folder") or str(Path.home())
        chosen = filedialog.askdirectory(parent=self, initialdir=start,
                                         title="Choose your person folder or Images folder")
        if not chosen:
            return
        images_dir = fl.find_images_dir(chosen)
        if images_dir is None:
            create = messagebox.askyesno(
                APP_NAME,
                "This folder does not contain the image folders "
                "(2_Image_Downloads and the others).\n\n"
                f"Do you want to create them in this folder?\n\n{chosen}",
                parent=self)
            if not create:
                return
            images_dir = Path(chosen)
            fl.Folders(images_dir).create_missing()
            self.log(f"Image folders created in {images_dir}")
        self._use_images_dir(images_dir)

    def _use_images_dir(self, images_dir):
        self.folders = fl.Folders(images_dir)
        missing = self.folders.missing()
        if missing:
            self.folders.create_missing()
        self.folder_text.set(str(images_dir))
        self.settings["last_folder"] = str(images_dir)
        save_settings(self.settings)
        self.log(f"── Folder: {images_dir}")
        self.log(f"   Zip files will be named Converted_images_{self.folders.person_name()}_part…_<date>_<time>.zip")
        self._step_done("1")
        self._refresh()

    def _save_pdf_naming(self):
        self.settings["pdf_naming"] = self.pdf_naming.get()
        save_settings(self.settings)
        self._set_buttons()

    def _step_done(self, step, partial=None):
        """Turns a step's title green with a tick, or orange with a count such
        as '84/87' when only part of it succeeded, and the steps after it back
        to blue: running step 3 again starts a new round for steps 4 and 5."""
        for number, (label, text) in self.step_titles.items():
            if number == step and partial:
                label.configure(text=f"{text}   {partial}", style="StepPartial.TLabel")
            elif number == step:
                label.configure(text=f"{text}   ✓", style="StepDone.TLabel")
            elif number > step:
                label.configure(text=text, style="Step.TLabel")

    def _refresh(self):
        if not self.folders:
            self.status_text.set("Choose a folder to start.")
        else:
            f = self.folders
            supplier = fl.count_files(f.supplier, IMAGE_EXTS)
            waiting = fl.count_files(f.downloads, IMAGE_EXTS)
            converted = fl.count_files(f.converted, {".jpg"})
            zips = len(waiting_zips(f))
            variants = len(load_variants(f))
            if variants:
                waiting = f"{waiting} (+{variants} variants)"
            self.status_text.set(
                f"Supplier images: {supplier}     ·     To convert: {waiting}     ·     "
                f"Ready to zip: {converted}     ·     Zips to upload: {zips}")
        self._rebuild_zip_list()
        self._refresh_cleanup()
        self._set_buttons()

    def _refresh_cleanup(self):
        """Shows how many files and how much space each folder takes."""
        sizes = ({key: cleanup.usage(dirs, which)
                  for key, _, _, dirs, which in cleanup.targets(self.folders)}
                 if self.folders else {})
        for key, (cb, label) in self.clean_checks.items():
            count, size = sizes.get(key, (0, 0))
            cb.configure(text=f"{label}   ({count} files, {cleanup.human_size(size)})"
                         if self.folders else label)

    def _rebuild_zip_list(self):
        """One checkbox per zip still in 3_ZIP_uploads_STEP. A tick survives
        the rebuild as long as that zip is still there."""
        c = COLORS
        for w in self.zip_list.winfo_children():
            w.destroy()
        self.zip_checks = []

        zips = waiting_zips(self.folders) if self.folders else []
        self.zip_vars = {z.name: self.zip_vars.get(z.name) or tk.BooleanVar(value=False)
                         for z in zips}
        if not zips:
            tk.Label(self.zip_list, text="No zip files waiting to be uploaded.",
                     bg=c["surface"], fg=c["muted"], font=(self.font, 9, "italic")).pack(anchor="w")
            return

        for i, z in enumerate(zips):
            size_mb = z.stat().st_size / (1024 * 1024)
            cb = ttk.Checkbutton(self.zip_list, text=f"{z.name}   ({size_mb:.1f} MB)",
                                 variable=self.zip_vars[z.name], style="Card.TCheckbutton")
            # Two columns: a round of 2,000 images is five zips, and one long
            # column would push the messages off the screen.
            cb.grid(row=i // 2, column=i % 2, sticky="w", padx=(0, 24), pady=1)
            self.zip_checks.append(cb)

    def _tick_all(self, value):
        for var in self.zip_vars.values():
            var.set(value)

    def _set_buttons(self):
        state = "disabled" if self.busy else "normal"
        for b in self.action_buttons + self.zip_checks:
            b.configure(state=state)
        if self.pdf_naming.get() == "rpa":
            # RPA files are dragged one by one, never zipped.
            self.pdf_zip_button.configure(state="disabled")

    def _need_folder(self):
        if self.folders:
            return True
        messagebox.showinfo(APP_NAME, "Choose your folder first (step 1).", parent=self)
        return False

    # ── running work ──────────────────────────────────────────────────

    @staticmethod
    def _outcome(good, failed):
        """`done` for _run: True when nothing failed, a count such as '84/87'
        when part of it did, False when nothing succeeded."""
        if not failed:
            return True
        return f"{good}/{good + failed}" if good else False

    def _run(self, title, work, step):
        """Runs `work()` in a background thread. `work` returns (result, done):
        result is an optional (kind, message) tuple to show in a dialog when
        it is finished; done is True (`step` turns green), a count such as
        '84/87' (orange, partly done) or False (stays as it is)."""
        if self.busy:
            return
        self.busy = True
        self._set_buttons()
        self.log("")
        self.log(f"── {title}")

        def worker():
            result, done = None, False
            try:
                result, done = work()
            except Exception as e:
                self.log(f"ERROR: {e}")
                self.log(traceback.format_exc())
                result = ("error", f"Something went wrong:\n\n{e}\n\nSee the messages for details.")
            self.after(0, lambda: self._finish(result, step, done))

        threading.Thread(target=worker, daemon=True).start()

    def _finish(self, result, step, done):
        self.busy = False
        if done:
            self._step_done(step, partial=done if isinstance(done, str) else None)
        self._refresh()
        if result and result[0] == "ask":
            # ("ask", question, file): opens the file on Yes.
            _, message, path = result
            if messagebox.askyesno(APP_NAME, message, icon="warning", parent=self):
                try:
                    os.startfile(str(path))
                except OSError as e:
                    messagebox.showerror(APP_NAME, f"Cannot open {path.name}:\n\n{e}", parent=self)
        elif result:
            kind, message = result
            show ={"error": messagebox.showerror, "warn": messagebox.showwarning,
                    "info": messagebox.showinfo}[kind]
            show(APP_NAME, message, parent=self)

    def download_rename(self):
        if not self._need_folder():
            return
        folders = self.folders

        def work():
            try:
                stats = sf.prepare(folders, log=self.log)
            except sf.ListInUse as e:
                return ("warn", str(e)), False
            if stats is None:
                return ("info", f"Fill in {sf.LIST_NAME} in 0_Supplier_Downloads first "
                                "(click 'Open list'), then try again."), False
            placed = stats["ok"] - stats["variants"]
            variants = (f"\n\n{stats['variants']} variant image(s) get their picture as .jpg "
                        "when you convert." if stats["variants"] else "")
            if stats["failed"]:
                message = (f"{len(stats['failed'])} row(s) failed and "
                           f"{placed} image(s) were placed in 2_Image_Downloads.\n\n"
                           f"The Result column in {stats['result_file'].name} says why." + variants)
                done = self._outcome(stats["ok"] + stats["skipped"], len(stats["failed"]))
                if stats["refused"]:
                    return ("ask", message
                            + f"\n\nThe website refused {stats['refused']} link(s). They are in "
                            f"the '{sf.REFUSED_SHEET}' sheet of {stats['result_file'].name}, with "
                            "the name to save each picture as with your browser.\n\n"
                            "Open the list now?",
                            stats["result_file"]), done
                return ("warn", message), done
            return ("info", f"{placed} image(s) placed in 2_Image_Downloads"
                            + (f", {stats['skipped']} skipped" if stats["skipped"] else "")
                            + "." + variants + "\n\nNext: step 3, Convert images."), True

        self._run("Download & rename", work, "2")

    def download_pdfs(self):
        if not self._need_folder():
            return
        folders, rpa = self.folders, self.pdf_naming.get() == "rpa"

        def work():
            try:
                stats = sp.prepare_pdfs(folders, rpa=rpa, log=self.log)
            except sf.ListInUse as e:
                return ("warn", str(e)), False
            if stats is None:
                return ("info", f"Fill in the {sf.PDF_SHEET} sheet of {sf.LIST_NAME} in "
                                "0_Supplier_Downloads first (click 'Open list'), then try again."), False
            where = f"{folders.pdfs.parent.name}\\{folders.pdfs.name}"
            renamed = (f"\n\n{stats['renamed']} PDF(s) already there were renamed to their SAP code."
                       if stats["renamed"] else "")
            if stats["same_language"]:
                # The files are placed, so this is a note, not a failure: the
                # website may simply have one document for every language.
                renamed += (f"\n\n{stats['same_language']} PDF(s) are the same file in two or more "
                            "languages. The website may have given its own language instead of "
                            "the one in the link. Open them and check: their Result in "
                            f"{sf.LIST_NAME} starts with 'Check the language'.")
            # The colour of step 2 stays about the images: PDFs do not go on
            # to steps 3-5, so they say nothing about where the round stands.
            if stats["failed"]:
                return ("warn", f"{len(stats['failed'])} row(s) failed and "
                                f"{stats['ok']} PDF(s) were placed in {where}.\n\n"
                                f"The Result column in {stats['result_file'].name} says why."
                                + renamed), False
            return ("info", f"{stats['ok']} PDF(s) placed in {where}"
                            + (f", {stats['skipped']} skipped" if stats["skipped"] else "")
                            + "." + renamed), False

        self._run("Download PDFs for " + ("RPA transfer" if rpa else "STEP upload"), work, "2")

    def make_pdf_zips(self):
        if not self._need_folder():
            return
        folders = self.folders

        def work():
            created = batch_zip_pdfs(folders, log=self.log)
            if not created:
                return ("info", "There are no PDFs with a STEP name to zip in the PDF folder.\n\n"
                                "Download PDFs with 'STEP upload' chosen first."), False
            # Like Download PDFs, this leaves the colour of step 2 alone.
            return ("info", f"{len(created)} zip file(s) are ready in "
                            f"{folders.pdfs.name}\\{folders.pdf_zips.name}.\n\n"
                            "Upload them to STEP, then tick them in step 5."), False

        self._run("Make PDF zips", work, "2")

    def archive_list(self):
        if not self._need_folder():
            return
        folders = self.folders
        try:
            images, pdfs = sf.list_rows(folders)
        except sf.ListInUse as e:
            messagebox.showwarning(APP_NAME, str(e), parent=self)
            return
        if not images + pdfs:
            messagebox.showinfo(APP_NAME, f"{sf.LIST_NAME} is already empty.", parent=self)
            return
        if not messagebox.askyesno(
                APP_NAME,
                f"Is this round finished?\n\n{sf.LIST_NAME} has {images} row(s) on the Images sheet "
                f"and {pdfs} on the PDF sheet. A copy with the results is saved in "
                f"0_Supplier_Downloads\\{fl.LISTS}, and the list is emptied for the next round.",
                parent=self):
            return

        def work():
            try:
                copy = sf.archive_list(folders, log=self.log)
            except sf.ListInUse as e:
                return ("warn", str(e)), False
            if copy is None:
                return ("info", f"{sf.LIST_NAME} is already empty."), False
            return ("info", f"The list is saved as {copy.name} in "
                            f"0_Supplier_Downloads\\{fl.LISTS}, and is empty again."), False

        self._run("Archive list", work, "2")

    def convert(self):
        if not self._need_folder():
            return
        folders, keep = self.folders, self.keep_originals.get()
        # Pictures still under a supplier's name would be zipped and reach
        # STEP like that: in November 2026 h-Green 12924.png etc. went in
        # straight to 2_Image_Downloads, step 2 was skipped, and STEP got
        # "h-Green 12924.jpg".
        try:
            unnamed = sorted(p.name for p in folders.downloads.iterdir()
                             if p.is_file() and p.suffix.lower() in IMAGE_EXTS
                             and not ag.NAME_PATTERN.match(p.stem))
        except OSError:
            unnamed = []
        if unnamed:
            shown = "\n".join(unnamed[:8]) + (f"\n… and {len(unnamed) - 8} more"
                                               if len(unnamed) > 8 else "")
            if not messagebox.askyesno(
                    APP_NAME,
                    f"{len(unnamed)} image(s) in 2_Image_Downloads have no SAP name:\n\n{shown}\n\n"
                    "Converted now, they keep that name and reach STEP like that.\n\n"
                    f"To rename them: put each file name in Source on the Images sheet of "
                    f"{sf.LIST_NAME}, with its SAP Code and Image number, and click "
                    "'Download & rename'.\n\nConvert them anyway?",
                    icon="warning", default="no", parent=self):
                return

        def work():
            stats = convert_images(folders, keep_originals=keep, log=self.log)
            if stats is None:
                return ("info", "There are no images in 2_Image_Downloads.\n\n"
                                "Put the downloaded images there and try again."), False
            checks = ag.check_folder(folders.converted)
            ag.log_summary(checks, self.log)
            self.log("")
            create_report(folders, log=self.log, checks=checks)

            warnings = []
            if stats["failed"]:
                warnings.append(f"{len(stats['failed'])} file(s) could not be converted. "
                                "They are still in 2_Image_Downloads; see the messages.")
            flagged = sum(1 for c in checks if c.problems)
            if flagged:
                warnings.append(f"{flagged} image(s) have a note on the Lyreco Asset Guidelines. "
                                "This is for information: they are converted and can be zipped "
                                "as usual. Click 'Open report' and see the 'Guidelines' sheet.")
            # Images that break the guidelines are converted all the same, so
            # only files that could not be converted count as failed.
            good = (sum(stats["converted"].values()) + stats["copied_jpg"]
                    + stats["skipped_duplicate"])
            done = self._outcome(good, len(stats["failed"]))
            if warnings:
                # Only notes on the guidelines: information, not a warning.
                return ("warn" if stats["failed"] else "info", "\n\n".join(warnings)), done
            return None, done

        self._run("Convert images", work, "3")

    def make_zips(self):
        if not self._need_folder():
            return
        folders, clean = self.folders, self.clean_zips.get()

        def work():
            created = batch_zip_files(folders, clean=clean, log=self.log)
            if not created:
                return ("info", "There are no converted images to zip.\n\n"
                                "Convert images first (step 3)."), False
            return ("info", f"{len(created)} zip file(s) are ready in 3_ZIP_uploads_STEP.\n\n"
                            "Upload them to STEP, then use step 5."), True

        self._run("Make zip files", work, "4")

    def zips_done(self):
        if not self._need_folder():
            return
        if not self.zip_vars:
            messagebox.showinfo(APP_NAME, "There are no zip files to move.", parent=self)
            return
        ticked = [name for name, var in self.zip_vars.items() if var.get()]
        if not ticked:
            messagebox.showinfo(APP_NAME, "Tick the zip files you have uploaded to STEP first.",
                                parent=self)
            return
        listing = "\n".join(f"  • {name}" for name in ticked)
        if not messagebox.askyesno(
                APP_NAME,
                f"Have these {len(ticked)} zip file(s) been uploaded to STEP?\n\n{listing}\n\n"
                "They will be moved to the DONE folder next to them.", parent=self):
            return
        folders = self.folders

        def work():
            move_zips_to_done(folders, names=ticked, log=self.log)
            # Green only once every zip is uploaded: parts of one round are
            # often uploaded at different moments.
            return None, not waiting_zips(folders)

        self._run("Move ticked zips to DONE", work, "5")

    def empty_folders(self, group, title):
        """Empties the ticked folders of one group: a tick under PDF never
        empties anything when the Images button is clicked, or the other way."""
        if not self._need_folder():
            return
        keys = [key for key, g, _ in cleanup.LABELS if g == group and self.clean_vars[key].get()]
        if not keys:
            messagebox.showinfo(APP_NAME, f"Tick the {title} folders you want to empty first.",
                                parent=self)
            return
        folders = self.folders
        chosen = [(label, cleanup.usage(dirs, which))
                  for key, _, label, dirs, which in cleanup.targets(folders) if key in keys]
        listing = "\n".join(f"  • {label.split(' (')[0]}: {count} files, {cleanup.human_size(size)}"
                             for label, (count, size) in chosen)
        total = cleanup.human_size(sum(size for _, (_, size) in chosen))
        report = ("\n\nThe report's count of images uploaded earlier starts again from zero."
                  if "uploaded" in keys else "")
        if not messagebox.askyesno(
                APP_NAME,
                f"Delete everything in these folders for good?\n\n{listing}\n\nTotal: {total}. "
                "The files do not go to the Recycle Bin of this computer; in a Teams folder, "
                "SharePoint's recycle bin keeps them for a while." + report,
                icon="warning", default="no", parent=self):
            return
        for key in keys:
            self.clean_vars[key].set(False)

        def work():
            deleted, freed, failed = cleanup.empty(folders, keys, log=self.log)
            if failed:
                return ("warn", f"{failed} file(s) could not be deleted; see the messages. "
                                f"{deleted} file(s) were deleted."), False
            return ("info", f"{deleted} file(s) deleted, {cleanup.human_size(freed)} freed."), False

        self._run(f"Clean up {title}", work, None)

    # ── opening things ────────────────────────────────────────────────

    def open_images(self):
        if self._need_folder():
            open_in_explorer(self.folders.images)

    def open_list(self):
        if self._need_folder():
            open_in_explorer(sf.make_template(self.folders))

    def open_supplier(self):
        if self._need_folder():
            self.folders.supplier.mkdir(parents=True, exist_ok=True)
            open_in_explorer(self.folders.supplier)

    def open_pdfs(self):
        if self._need_folder():
            self.folders.pdfs.mkdir(parents=True, exist_ok=True)
            open_in_explorer(self.folders.pdfs)

    def open_zips(self):
        if self._need_folder():
            self.folders.zips.mkdir(parents=True, exist_ok=True)
            open_in_explorer(self.folders.zips)

    def open_report(self):
        if not self._need_folder():
            return
        report = latest_report(self.folders)
        if report is None:
            messagebox.showinfo(APP_NAME, "There is no report yet. Convert images first.",
                                parent=self)
            return
        open_in_explorer(report)


def self_test(result_file):
    """Renames a supplier image through the list, converts one image of every
    supported format in a temp folder and writes PASS/FAIL to `result_file`.

    Exists for the built exe: PyInstaller decides by itself which image
    plugins to pack, and a missing AVIF or HEIC decoder only shows up when
    someone converts their first .avif or .heic. The exe has no console, hence
    the file.
    """
    import re
    import shutil
    import tempfile
    import zipfile
    from openpyxl import load_workbook
    from PIL import Image

    # (extension, mode, colour): the png has transparency, the tif is CMYK as
    # supplier TIFFs often are, the gif is a palette image like real GIFs.
    samples = [
        ("avif", "RGB", (200, 0, 0)),
        ("webp", "RGB", (200, 0, 0)),
        ("png", "RGBA", (0, 0, 0, 0)),
        ("jpg", "RGB", (200, 0, 0)),
        ("tif", "CMYK", (0, 255, 255, 0)),
        ("gif", "P", 1),
        ("bmp", "RGB", (200, 0, 0)),
        ("heic", "RGB", (200, 0, 0)),
    ]

    lines, ok = [], True
    with tempfile.TemporaryDirectory() as tmp:
        f = fl.Folders(Path(tmp) / "Self Test" / "Assets_downloads" / "Images")
        f.create_missing()

        # A PNG listed as .jpg must arrive as .png; the repeated row is skipped.
        Image.new("RGBA", (16, 16), (0, 0, 0, 0)).save(f.supplier / "24-185_d0.png")
        sf.make_template(f)
        wb = load_workbook(sf.list_path(f))
        # Variant 444 has no source and gets the two images of its PG ID.
        for r, row in enumerate([("", "", "", "24-185_d0.png", "111.jpg"),
                                 ("", "", "", "24-185_d0.png", "222_d1.jpg"),
                                 ("", "", "", "24-185_d0.png", "222_d1.jpg"),
                                 ("333", "PG_1", 0, "24-185_d0.png", ""),
                                 ("333", "PG_1", 1, "24-185_d0.png", ""),
                                 ("444", "PG_1", "", "", "")], start=2):
            for c, value in enumerate(row, start=1):
                wb[sf.IMAGES_SHEET].cell(row=r, column=c, value=None if value == "" else value)
        # A PDF row, a "PDF" that is really a web page (refused), and variant
        # 556 that gets the document of its PG ID.
        (f.supplier / "sheet.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
        (f.supplier / "page.pdf").write_bytes(b"<html>Not found</html>")
        for r, row in enumerate([("111", "", "SDS", "NLBX", 2026, 1, 5, "sheet.pdf"),
                                 ("111", "", "TS", "ENBX", 2026, 1, 5, "page.pdf"),
                                 ("555", "PG_2", "IFU", "FRBX", 2026, 1, 5, "sheet.pdf"),
                                 ("556", "PG_2")], start=2):
            for c, value in enumerate(row, start=1):
                wb[sf.PDF_SHEET].cell(row=r, column=c, value=value or None)
        wb.save(sf.list_path(f))
        renamed = sf.prepare(f, log=lambda _: None)
        # The variant's pictures are not placed, but copied after conversion.
        rename_ok = (renamed is not None and renamed["ok"] == 6 and renamed["skipped"] == 1
                     and renamed["variants"] == 2
                     and all((f.downloads / n).exists() for n in
                             ["111.png", "222_d1.png", "333.png", "333_d1.png"])
                     and not (f.downloads / "444.png").exists()
                     and (f.supplier_done / "24-185_d0.png").exists())
        lines.append(f"rename: {'ok' if rename_ok else renamed}")
        # Empty New name cells get the name the tool used, a variant all of
        # its names; a name typed in (111.jpg) stays as it is.
        listed = {n: name for n, _, _, _, _, name in sf.read_list(sf.list_path(f))}
        names_ok = listed == {2: "111.jpg", 3: "222_d1.jpg", 4: "222_d1.jpg",
                              5: "333.jpg", 6: "333_d1.jpg", 7: "444.jpg, 444_d1.jpg"}
        lines.append(f"new names: {'ok' if names_ok else listed}")
        rename_ok = rename_ok and names_ok
        pdfs = sp.prepare_pdfs(f, log=lambda _: None)
        pdf_ok = (pdfs is not None and pdfs["ok"] == 3 and len(pdfs["failed"]) == 1
                  and (f.pdfs / "Safety Data Sheet" / "NL" / "SDS_NLBX_111_2026-01-05.pdf").exists()
                  and (f.pdfs / "Instruction for Use" / "FR" / "IFU_FRBX_556_2026-01-05.pdf").exists())
        lines.append(f"pdf: {'ok' if pdf_ok else pdfs}")

        # RPA naming, in a person folder of its own: a STEP name already
        # there is renamed to the SAP code, the same SAP code goes to two
        # folders without clashing, and every language folder gets DONE.
        r = fl.Folders(Path(tmp) / "RPA Test" / "Assets_downloads" / "Images")
        r.create_missing()
        (r.supplier / "sheet.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
        old = r.pdfs / "Technical Sheet" / "EN"
        old.mkdir(parents=True)
        (old / "TS_ENBX_888_2026-01-05.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
        sf.make_template(r)
        wb = load_workbook(sf.list_path(r))
        for row_number, row in enumerate([("777", "", "SDS", "NLBX", 2026, 1, 5, "sheet.pdf"),
                                          ("777", "", "TS", "ENBX", 2026, 1, 5, "sheet.pdf")],
                                         start=2):
            for c, value in enumerate(row, start=1):
                wb[sf.PDF_SHEET].cell(row=row_number, column=c, value=value or None)
        wb.save(sf.list_path(r))
        rpa = sp.prepare_pdfs(r, rpa=True, log=lambda _: None)
        rpa_ok = (rpa is not None and rpa["ok"] == 2 and rpa["renamed"] == 1
                  and (old / "888.pdf").exists() and (old / "777.pdf").exists()
                  and (r.pdfs / "Safety Data Sheet" / "NL" / "777.pdf").exists()
                  and all((d / fl.PDFS_DONE).is_dir() for d in sp.language_folders(r))
                  and (f.pdfs / "Safety Data Sheet" / "NL" / fl.PDFS_DONE).is_dir())
        lines.append(f"pdf rpa: {'ok' if rpa_ok else rpa}")

        # PDF zips: the three STEP-named PDFs go into one zip and to the DONE
        # next to them, replacing an older one there; a name of its own stays.
        sds = f.pdfs / "Safety Data Sheet" / "NL"
        (sds / fl.PDFS_DONE / "SDS_NLBX_111_2026-01-05.pdf").write_bytes(b"old")
        (sds / "notes.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
        pdf_zips = batch_zip_pdfs(f, log=lambda _: None)
        names = (zipfile.ZipFile(pdf_zips[0]).namelist() if len(pdf_zips) == 1 else [])
        moved = move_zips_to_done(f, names=[z.name for z in pdf_zips], log=lambda _: None)
        pdf_zip_ok = (sorted(names) == ["IFU_FRBX_555_2026-01-05.pdf", "IFU_FRBX_556_2026-01-05.pdf",
                                        "SDS_NLBX_111_2026-01-05.pdf"]
                      and (sds / fl.PDFS_DONE / "SDS_NLBX_111_2026-01-05.pdf").read_bytes() != b"old"
                      and not (sds / "SDS_NLBX_111_2026-01-05.pdf").exists()
                      and (sds / "notes.pdf").exists()
                      and (f.pdfs / "Instruction for Use" / "FR" / fl.PDFS_DONE
                           / "IFU_FRBX_556_2026-01-05.pdf").exists()
                      and moved == 1 and (f.pdf_zips_done / pdf_zips[0].name).exists()
                      and not (f.pdf_zips / fl.PDFS_DONE / fl.PDFS_DONE).exists())
        lines.append(f"pdf zips: {'ok' if pdf_zip_ok else names}")

        # Run again with the same list after zipping: the documents are in
        # DONE now and are skipped, not downloaded and zipped again.
        again = sp.prepare_pdfs(f, log=lambda _: None)
        pdf_again_ok = (again is not None and again["ok"] == 0 and again["skipped"] == 3
                        and len(again["failed"]) == 1)
        lines.append(f"pdf again: {'ok' if pdf_again_ok else again}")

        # Clean up of the PDF group: the PDF DONE folders, PDF/ZIP/DONE and
        # the supplier PDFs (sheet.pdf) in 0_Supplier_Downloads/DONE are
        # emptied; the folders, desktop.ini and the supplier images stay.
        (sds / fl.PDFS_DONE / "desktop.ini").write_text("[.ShellClassInfo]")
        deleted, _, failed = cleanup.empty(f, {"pdf_done", "pdf_zips_done", "supplier_pdfs"},
                                           log=lambda _: None)
        clean_ok = (deleted == 5 and not failed
                    and cleanup.usage([sds / fl.PDFS_DONE]) == (0, 0)
                    and (sds / fl.PDFS_DONE / "desktop.ini").exists()
                    and f.pdf_zips_done.is_dir() and not any(f.pdf_zips_done.iterdir())
                    and not (f.supplier_done / "sheet.pdf").exists()
                    and (f.supplier_done / "24-185_d0.png").exists())
        lines.append(f"clean up: {'ok' if clean_ok else (deleted, failed)}")
        ok = ok and rename_ok and pdf_ok and rpa_ok and pdf_zip_ok and pdf_again_ok and clean_ok

        for ext, mode, color in samples:
            try:
                Image.new(mode, (16, 16), color).save(f.downloads / f"1{ext}.{ext}")
            except Exception as e:
                lines.append(f"FAIL cannot write .{ext}: {e}")
                ok = False
        # A PNG with a text chunk over Pillow's 1 MB limit, as Ansell PNGs
        # carry their Photoshop layers: it must convert, not stay behind.
        from PIL import PngImagePlugin
        text = PngImagePlugin.PngInfo()
        text.add_text("Raw profile type tiff:37724", "0" * (2 * 1024 * 1024), zip=True)
        Image.new("RGBA", (16, 16), (0, 0, 0, 0)).save(f.downloads / "1bigtext.png", pnginfo=text)
        stats = convert_images(f, log=lambda _: None)
        big_text_ok = (f.converted / "1bigtext.jpg").exists()
        lines.append(f"png with big text: {'ok' if big_text_ok else 'not converted'}")
        ok = ok and big_text_ok
        variants_ok = (stats is not None and stats["variants"] == 2
                       and (f.converted / "444.jpg").exists()
                       and (f.converted / "444_d1.jpg").exists() and not load_variants(f))
        lines.append(f"variants: {'ok' if variants_ok else stats and stats['variants']}")
        ok = ok and variants_ok
        report = create_report(f, log=lambda _: None)
        # An old-style zip of the same name already in DONE must survive.
        f.zips_done.mkdir(parents=True, exist_ok=True)
        (f.zips_done / "old.zip").write_bytes(b"earlier upload")
        zips = batch_zip_files(f, log=lambda _: None)
        stamp_ok = (len(zips) == 1 and re.fullmatch(
            r"Converted_images_.+_part1_of_1_\d{4}-\d{2}-\d{2}_\d{6}\.zip", zips[0].name))
        if zips:
            # Same name waiting and in DONE: moving must not overwrite.
            shutil.copy(zips[0], f.zips_done / zips[0].name)
            move_zips_to_done(f, log=lambda _: None)
            stamp_ok = (stamp_ok and (f.zips_done / "old.zip").read_bytes() == b"earlier upload"
                        and (f.zips_done / f"{zips[0].stem}_2.zip").exists())
        lines.append(f"zip names with time: {'ok' if stamp_ok else [z.name for z in zips]}")
        ok = ok and bool(stamp_ok)

        # The same list again after zipping: every image is in 5_Uploaded and
        # is skipped instead of downloaded again. Then the list is archived
        # and empty, with its formulas and How to back.
        again = sf.prepare(f, log=lambda _: None)
        again_ok = again is not None and again["ok"] == 0 and not again["failed"]
        lines.append(f"rename again: {'ok' if again_ok else again}")
        archived = sf.archive_list(f, log=lambda _: None)
        wb = load_workbook(sf.list_path(f))
        archive_ok = (archived is not None and archived.parent == f.lists
                      and sf.list_rows(f) == (0, 0)
                      and len(sf.read_rows(load_workbook(archived)[sf.IMAGES_SHEET],
                                           sf.HEADERS[:5])) == 6
                      and str(wb[sf.PDF_SHEET]["I2"].value).startswith("=")
                      and wb.sheetnames == [sf.IMAGES_SHEET, sf.PDF_SHEET, sf.HOWTO_SHEET])
        lines.append(f"archive list: {'ok' if archive_ok else archived}")
        ok = ok and again_ok and archive_ok
        lines.append(f"avif support: {AVIF_SUPPORTED}, heic support: {HEIC_SUPPORTED}")
        lines.append(f"failed: {stats['failed'] if stats else 'no stats'}")
        lines.append(f"report: {report is not None}, zips: {len(zips)}")
        ok = (ok and AVIF_SUPPORTED and HEIC_SUPPORTED and stats and not stats["failed"]
              and report and len(zips) == 1)
    blocked_ok, blocked_line = self_test_blocked()
    lines.append(blocked_line)
    ok = ok and blocked_ok
    long_ok, long_line = self_test_long_path()
    lines.append(long_line)
    ok = ok and long_ok
    downloads_ok, downloads_line = self_test_in_downloads()
    lines.append(downloads_line)
    ok = ok and downloads_ok
    language_ok, language_line = self_test_pdf_language()
    lines.append(language_line)
    ok = ok and language_ok
    # The header logo is a data file the spec must pack; a missing one only
    # shows as an empty corner, so it is checked here.
    lines.append(f"logo: {'ok' if logo_path().is_file() else 'missing'}")
    ok = ok and logo_path().is_file()
    lines.insert(0, "PASS" if ok else "FAIL")
    Path(result_file).write_text("\n".join(lines), encoding="utf-8")
    return 0 if ok else 1


def self_test_blocked():
    """A local website that refuses everything, as ansell.com did: after
    REFUSALS_TO_STOP refusals the other links are not asked any more, and
    requests to one website keep PAUSE apart. Returns (ok, line)."""
    import http.server
    import tempfile
    import threading
    import time

    hits = []

    class Refuse(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            hits.append(time.monotonic())
            self.send_error(403)

        def log_message(self, *args):
            pass

    server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Refuse)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    pause = sf.PAUSE
    sf.PAUSE = 0.3
    try:
        sf.start_round()
        start = time.monotonic()
        with tempfile.TemporaryDirectory() as tmp:
            errors = [sf.download(f"http://127.0.0.1:{server.server_address[1]}/{i}.jpg",
                                  Path(tmp) / f"{i}.jpg") for i in range(6)]
        # Timed on the tool's side: gaps seen by the server vary with how fast
        # each request arrives (0.09 s once, for a pause of 0.3 s). Each
        # request after the first waits PAUSE after the one before it.
        took = time.monotonic() - start
        refused = sf.REFUSALS_TO_STOP
        ok = (errors[:refused] == ["HTTP 403"] * refused
              and errors[refused:] == [sf.BLOCKED] * (6 - refused)
              and 0 < len(hits) <= 2 * refused
              and took >= (len(hits) - 1) * sf.PAUSE * 0.95
              and sf.blocked_hosts() == ["127.0.0.1"])
        sf.start_round()
        ok = ok and not sf.blocked_hosts()
        line = f"blocked website: {'ok' if ok else (errors, len(hits), round(took, 2))}"
        hand_ok, hand_line = self_test_by_hand(server.server_address[1], hits)
        ok = ok and hand_ok
        line += "\n" + hand_line
    finally:
        sf.PAUSE = pause
        sf.start_round()
        server.shutdown()
    return ok, line


def self_test_by_hand(port, hits):
    """Two links the website refuses, and a variant of their PG ID: the round
    writes REFUSED_SHEET with the names to save them as, and a Saved tick
    survives the next round. Saved by hand under those names, the next round
    uses the files without asking the website, passes them on to the variant
    and removes the sheet."""
    import tempfile
    from openpyxl import load_workbook
    from PIL import Image
    from image_convert import load_variants

    with tempfile.TemporaryDirectory() as tmp:
        f = fl.Folders(Path(tmp) / "Hand Test" / "Assets_downloads" / "Images")
        f.create_missing()
        sf.make_template(f)
        wb = load_workbook(sf.list_path(f))
        ws = wb[sf.IMAGES_SHEET]
        ws.append([11111111, "PG_1", 0, f"http://127.0.0.1:{port}/a.ashx"])
        ws.append([11111111, "PG_1", 1, f"http://127.0.0.1:{port}/b.ashx"])
        ws.append([22222222, "PG_1", None, None])
        # Same picture as 11111111, without a PG ID: one file saved by hand
        # must do for both (it looked only for 44444444 in 1.9.2).
        ws.append([44444444, None, 0, f"http://127.0.0.1:{port}/a.ashx"])
        wb.save(sf.list_path(f))
        (f.supplier / sf.OLD_REFUSED_PAGE).write_text("1.9.2", encoding="utf-8")

        def refused_rows():
            wb = load_workbook(sf.list_path(f))
            if sf.REFUSED_SHEET not in wb.sheetnames:
                return None
            return [list(r) for r in wb[sf.REFUSED_SHEET].iter_rows(min_row=2, values_only=True)]

        first = sf.prepare(f, log=lambda m: None)
        sheet = refused_rows() or []
        first_ok = (first["refused"] == 2 and len(first["failed"]) == 5
                    and not (f.supplier / sf.OLD_REFUSED_PAGE).exists()
                    and [r[:2] for r in sheet] == [["11111111", "22222222, 44444444"],
                                                   ["11111111_d1", "22222222_d1"]])
        # A tick in Saved survives a round in which the link is refused again.
        wb = load_workbook(sf.list_path(f))
        wb[sf.REFUSED_SHEET]["D2"] = "Yes"
        wb.save(sf.list_path(f))
        sf.prepare(f, log=lambda m: None)
        first_ok = first_ok and [r[3] for r in refused_rows() or []] == ["Yes", None]
        Image.new("RGB", (40, 40), "red").save(f.supplier / "11111111.png")
        Image.new("RGB", (40, 40), "blue").save(f.supplier / "11111111_d1.ashx", "JPEG")
        asked = len(hits)
        second = sf.prepare(f, log=lambda m: None)
        second_ok = (second["ok"] == 5 and not second["failed"] and second["moved"] == 2
                     and (f.downloads / "44444444.png").exists()
                     and len(hits) == asked and refused_rows() is None
                     and (f.downloads / "11111111.png").exists()
                     and (f.downloads / "11111111_d1.jpg").exists()
                     and load_variants(f) == {"22222222": "11111111", "22222222_d1": "11111111_d1"})
    ok = first_ok and second_ok
    return ok, f"saved by hand: {'ok' if ok else (first, second)}"


def self_test_long_path():
    """A supplier file whose full path is over Windows' limit gets "path too
    long", not "not an image". The limit is lowered for the test: this
    laptop cannot even create a path over 259 characters."""
    import tempfile
    from openpyxl import load_workbook
    from PIL import Image

    limit = sf.MAX_PATH
    try:
        with tempfile.TemporaryDirectory() as tmp:
            f = fl.Folders(Path(tmp) / "Long Test" / "Assets_downloads" / "Images")
            f.create_missing()
            sf.make_template(f)
            short, long_name = "short.png", "a-very-long-supplier-file-name.png"
            for name in (short, long_name):
                Image.new("RGB", (40, 40), "red").save(f.supplier / name)
            wb = load_workbook(sf.list_path(f))
            wb[sf.IMAGES_SHEET].append([33333333, None, 0, short])
            wb[sf.IMAGES_SHEET].append([33333333, None, 1, long_name])
            wb.save(sf.list_path(f))
            sf.MAX_PATH = len(str((f.supplier / short).absolute())) + 10
            stats = sf.prepare(f, log=lambda m: None)
            ok = (stats["ok"] == 1
                  and stats["failed"] == [(3, f"Failed: {sf.NAME_TOO_LONG}")]
                  and (f.supplier / long_name).exists())
    finally:
        sf.MAX_PATH = limit
    return ok, f"path too long: {'ok' if ok else stats}"


def self_test_pdf_language():
    """A local website that, like exacompta.com, answers in the language the
    request asks for and ignores the URL: the NLBX and FRBX rows of one link
    must get a Dutch and a French document, not the same one twice."""
    import http.server
    import tempfile
    import threading
    from openpyxl import load_workbook

    class ByLanguage(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            # /same/ ignores the language, as a website with a cookie does.
            asked = "fixed" if "/same/" in self.path else self.headers.get("Accept-Language", "none")
            # A translation is seldom the same size: Dutch runs longer here.
            title = {"nl": "Productfiche", "fr": "Fiche produit"}.get(asked[:2], "Fiche produit")
            body = (b"%PDF-1.4\n1 0 obj << /Title (" + title.encode() + b") >> endobj\n% "
                    + asked.encode() + b"\n%%EOF\n")
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *args):
            pass

    server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), ByLanguage)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    pause = sf.PAUSE
    sf.PAUSE = 0
    try:
        sf.start_round()
        with tempfile.TemporaryDirectory() as tmp:
            f = fl.Folders(Path(tmp) / "Language Test" / "Assets_downloads" / "Images")
            f.create_missing()
            sf.make_template(f)
            url = f"http://127.0.0.1:{server.server_address[1]}/product/45313D/pdf"
            wb = load_workbook(sf.list_path(f))
            same = url.replace("/product/", "/same/")
            for r, (sap, language, link) in enumerate([("23020061", "NLBX", url),
                                                       ("23020061", "FRBX", url),
                                                       ("23002148", "NLBX", same),
                                                       ("23002148", "FRBX", same)], start=2):
                for c, value in enumerate([sap, None, "TS", language, 2026, 11, 17, link],
                                          start=1):
                    wb[sf.PDF_SHEET].cell(row=r, column=c, value=value)
            wb.save(sf.list_path(f))
            stats = sp.prepare_pdfs(f, rpa=True, log=lambda _: None)
            sheet = f.pdfs / "Technical Sheet"
            got = {lang: (sheet / lang / "23020061.pdf").read_bytes() if (sheet / lang / "23020061.pdf").exists()
                   else b"" for lang in ("NL", "FR")}
            result = [load_workbook(sf.list_path(f))[sf.PDF_SHEET].cell(row=r, column=sf.PDF_RESULT_COLUMN).value
                      for r in range(2, 6)]
            # The right language for the first link; the second gives one
            # file twice, which both its rows flag in yellow.
            ok = (stats is not None and stats["ok"] == 4 and stats["same_language"] == 2
                  and b"nl-BE" in got["NL"] and b"fr-BE" in got["FR"]
                  and result[0].startswith("OK") and result[1].startswith("OK")
                  and result[2].startswith("Check the language: same file as FRBX")
                  and result[3].startswith("Check the language: same file as NLBX"))
            got["result"] = result
    finally:
        sf.PAUSE = pause
        sf.start_round()
        server.shutdown()
    return ok, f"pdf language: {'ok' if ok else (stats, got)}"


def self_test_in_downloads():
    """Supplier pictures put straight into 2_Image_Downloads: a Source naming
    one gives it its SAP name, also when only the extension differs; one that
    already has its SAP name is OK; a row skipped because its SAP name is
    uploaded still takes the file out; one that fails goes to
    0_Supplier_Downloads. No supplier name stays behind for Convert."""
    import tempfile
    from openpyxl import load_workbook
    from PIL import Image

    with tempfile.TemporaryDirectory() as tmp:
        f = fl.Folders(Path(tmp) / "Downloads Test" / "Assets_downloads" / "Images")
        f.create_missing()
        sf.make_template(f)
        for name in ("h-Green 1.png", "h-Green 2.jpg", "44444443.png", "h-Green 4.png"):
            Image.new("RGB", (40, 40), "red").save(f.downloads / name)
        (f.downloads / "h-Green 5.png").write_bytes(b"<html>not a picture</html>")
        Image.new("RGB", (40, 40), "red").save(f.uploaded / "44444445.jpg")
        wb = load_workbook(sf.list_path(f))
        for row in ([44444441, None, 0, "h-Green 1.png"],
                    [44444442, None, 0, "h-Green 2.png"],      # saved as .jpg
                    [44444443, None, 0, "44444443.png"],       # already named
                    [44444444, None, 0, "h-Green 4.png"],
                    [44444445, None, 0, "h-Green 4.png"],      # already uploaded
                    [44444446, None, 0, "h-Green 5.png"]):     # not a picture
            wb[sf.IMAGES_SHEET].append(row)
        wb.save(sf.list_path(f))
        stats = sf.prepare(f, log=lambda m: None)
        left = sorted(p.name for p in f.downloads.iterdir())
        ok = (stats is not None and stats["ok"] == 4 and stats["skipped"] == 1
              and len(stats["failed"]) == 1
              and left == ["44444441.png", "44444442.jpg", "44444443.png", "44444444.png"]
              and all((f.supplier_done / n).exists()
                      for n in ("h-Green 1.png", "h-Green 2.jpg", "h-Green 4.png"))
              and (f.supplier / "h-Green 5.png").exists())
    return ok, f"source in 2_Image_Downloads: {'ok' if ok else (stats, left)}"


def main():
    if len(sys.argv) == 3 and sys.argv[1] == "--self-test":
        sys.exit(self_test(sys.argv[2]))
    if sys.platform == "win32":
        # Sharp text on high-DPI screens instead of a blurry scaled bitmap.
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    App().mainloop()


if __name__ == "__main__":
    main()
