"""
Image Converter for STEP: a small window around the image workflow, for
people who should not need a terminal or Python.

Pick your folder, then click through the steps:
  1. Choose your folder
  2. Download & rename   (supplier_files)
  3. Convert images      (image_convert + sap_code_report)
  4. Make zip files      (zip_batches)
  5. After uploading     (move the zips to DONE)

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
import folders as fl
import supplier_files as sf
import supplier_pdfs as sp
from image_convert import (AVIF_SUPPORTED, HEIC_SUPPORTED, IMAGE_EXTS, convert_images,
                           load_variants)
from lyreco_theme import COLORS, resolve_fonts
from sap_code_report import create_report, latest_report
from version import APP_NAME, APP_VERSION
from zip_batches import batch_zip_files, move_zips_to_done, waiting_zips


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
        tk.Label(header, text=APP_NAME, bg=c["primary"], fg="white",
                 font=(self.font, 16, "bold")).pack(side="left", padx=20, pady=14)
        tk.Label(header, text=f"version {APP_VERSION}", bg=c["primary"], fg=c["primary_muted"],
                 font=(self.font, 9)).pack(side="right", padx=20)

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
                         "extension (a .png stays .png). Skip this step if your images already "
                         "have SAP names. Documents go on the PDF sheet and land in the PDF folder "
                         "next to Images, e.g. SDS_NLBX_14731396_2026-10-21.pdf.")
        self._button(row, "Download & rename", self.download_rename, primary=True)
        self._button(row, "Open list", self.open_list)
        self._button(row, "Open supplier folder", self.open_supplier)
        # A row of its own: PDFs are a separate job, done when a supplier sends
        # documents, and five buttons on one row do not fit a narrow window.
        pdf_row = ttk.Frame(self.nametowidget(row.winfo_parent()), style="Card.TFrame", padding=0)
        pdf_row.configure(borderwidth=0)
        pdf_row.pack(fill="x", pady=(8, 0))
        self._button(pdf_row, "Download PDFs", self.download_pdfs)
        self._button(pdf_row, "Open PDF folder", self.open_pdfs)

        # 3. convert
        row = self._card(steps, "3", "Convert images",
                         "Put the downloaded images in 2_Image_Downloads first (.png, .webp, "
                         ".avif, .tif, .gif, .bmp, .heic, .psd or .jpg). Everything is "
                         "converted to .jpg with a white background, then checked against the "
                         "Lyreco Asset Guidelines. An Excel report shows "
                         "which images are missing per SAP code and which break the guidelines.")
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
                         "Tick the zip files you have uploaded. They move to "
                         "3_ZIP_uploads_STEP\\DONE, so only zips that still need uploading remain.")
        # One checkbox per waiting zip, rebuilt by _refresh(). Parts of one
        # round are often uploaded at different moments, hence per zip.
        self.zip_list = tk.Frame(self.nametowidget(row.winfo_parent()), bg=c["surface"])
        self.zip_list.pack(fill="x", pady=(0, 8), before=row)
        self.zip_vars = {}
        self.zip_checks = []
        self._button(row, "Move ticked zips to DONE", self.zips_done)
        self._button(row, "Tick all", lambda: self._tick_all(True))
        self._button(row, "Untick all", lambda: self._tick_all(False))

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
        self.log(f"   Zip files will be named Converted_images_{self.folders.person_name()}_part…")
        self._step_done("1")
        self._refresh()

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
            zips = fl.count_files(f.zips, {".zip"})
            variants = len(load_variants(f))
            if variants:
                waiting = f"{waiting} (+{variants} variants)"
            self.status_text.set(
                f"Supplier images: {supplier}     ·     To convert: {waiting}     ·     "
                f"Ready to zip: {converted}     ·     Zips to upload: {zips}")
        self._rebuild_zip_list()
        self._set_buttons()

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
        if result:
            kind, message = result
            show = {"error": messagebox.showerror, "warn": messagebox.showwarning,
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
                return ("warn", f"{len(stats['failed'])} row(s) failed and "
                                f"{placed} image(s) were placed in 2_Image_Downloads.\n\n"
                                f"The Result column in {stats['result_file'].name} says why."
                                + variants), \
                    self._outcome(stats["ok"] + stats["skipped"], len(stats["failed"]))
            return ("info", f"{placed} image(s) placed in 2_Image_Downloads"
                            + (f", {stats['skipped']} skipped" if stats["skipped"] else "")
                            + "." + variants + "\n\nNext: step 3, Convert images."), True

        self._run("Download & rename", work, "2")

    def download_pdfs(self):
        if not self._need_folder():
            return
        folders = self.folders

        def work():
            try:
                stats = sp.prepare_pdfs(folders, log=self.log)
            except sf.ListInUse as e:
                return ("warn", str(e)), False
            if stats is None:
                return ("info", f"Fill in the {sf.PDF_SHEET} sheet of {sf.LIST_NAME} in "
                                "0_Supplier_Downloads first (click 'Open list'), then try again."), False
            where = f"{folders.pdfs.parent.name}\\{folders.pdfs.name}"
            # The colour of step 2 stays about the images: PDFs do not go on
            # to steps 3-5, so they say nothing about where the round stands.
            if stats["failed"]:
                return ("warn", f"{len(stats['failed'])} row(s) failed and "
                                f"{stats['ok']} PDF(s) were placed in {where}.\n\n"
                                f"The Result column in {stats['result_file'].name} says why."), False
            return ("info", f"{stats['ok']} PDF(s) placed in {where}"
                            + (f", {stats['skipped']} skipped" if stats["skipped"] else "")
                            + "."), False

        self._run("Download PDFs", work, "2")

    def convert(self):
        if not self._need_folder():
            return
        folders, keep = self.folders, self.keep_originals.get()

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
                warnings.append(f"{flagged} image(s) do not meet the Lyreco Asset Guidelines. "
                                "Click 'Open report' and see the 'Guidelines' sheet.")
            # Images that break the guidelines are converted all the same, so
            # only files that could not be converted count as failed.
            good = (sum(stats["converted"].values()) + stats["copied_jpg"]
                    + stats["skipped_duplicate"])
            done = self._outcome(good, len(stats["failed"]))
            if warnings:
                return ("warn", "\n\n".join(warnings)), done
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
                "They will be moved to 3_ZIP_uploads_STEP\\DONE.", parent=self):
            return
        folders = self.folders

        def work():
            move_zips_to_done(folders, names=ticked, log=self.log)
            # Green only once every zip is uploaded: parts of one round are
            # often uploaded at different moments.
            return None, not waiting_zips(folders)

        self._run("Move ticked zips to DONE", work, "5")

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
    import tempfile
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
        pdfs = sp.prepare_pdfs(f, log=lambda _: None)
        pdf_ok = (pdfs is not None and pdfs["ok"] == 3 and len(pdfs["failed"]) == 1
                  and (f.pdfs / "Safety Data Sheet" / "NL" / "SDS_NLBX_111_2026-01-05.pdf").exists()
                  and (f.pdfs / "Instruction for Use" / "FR" / "IFU_FRBX_556_2026-01-05.pdf").exists())
        lines.append(f"pdf: {'ok' if pdf_ok else pdfs}")
        ok = ok and rename_ok and pdf_ok

        for ext, mode, color in samples:
            try:
                Image.new(mode, (16, 16), color).save(f.downloads / f"1{ext}.{ext}")
            except Exception as e:
                lines.append(f"FAIL cannot write .{ext}: {e}")
                ok = False
        stats = convert_images(f, log=lambda _: None)
        variants_ok = (stats is not None and stats["variants"] == 2
                       and (f.converted / "444.jpg").exists()
                       and (f.converted / "444_d1.jpg").exists() and not load_variants(f))
        lines.append(f"variants: {'ok' if variants_ok else stats and stats['variants']}")
        ok = ok and variants_ok
        report = create_report(f, log=lambda _: None)
        zips = batch_zip_files(f, log=lambda _: None)
        lines.append(f"avif support: {AVIF_SUPPORTED}, heic support: {HEIC_SUPPORTED}")
        lines.append(f"failed: {stats['failed'] if stats else 'no stats'}")
        lines.append(f"report: {report is not None}, zips: {len(zips)}")
        ok = (ok and AVIF_SUPPORTED and HEIC_SUPPORTED and stats and not stats["failed"]
              and report and len(zips) == 1)
    lines.insert(0, "PASS" if ok else "FAIL")
    Path(result_file).write_text("\n".join(lines), encoding="utf-8")
    return 0 if ok else 1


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
