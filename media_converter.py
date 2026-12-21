"""Media Converter - offline GUI that converts PDF, PowerPoint, HEIC and images to JPEG or PNG."""

import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
from dataclasses import dataclass
from pathlib import Path

import customtkinter as ctk
import pillow_heif
import pypdfium2 as pdfium
from PIL import Image, ImageOps
from tkinter import filedialog

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:  # drag and drop is optional
    TkinterDnD = None

pillow_heif.register_heif_opener()

APP_NAME = "Media Converter"
CONFIG_DIR = Path(os.getenv("APPDATA", Path.home())) / "MediaConverter"
CONFIG_FILE = CONFIG_DIR / "settings.json"
BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))

OUTPUT_FORMATS = {"JPEG": ".jpg", "PNG": ".png"}
QUALITY_CHOICES = ["75", "85", "90", "95", "100"]
DPI_CHOICES = ["96", "150", "200", "300"]

PDF_EXT = {".pdf"}
POWERPOINT_EXT = {".pptx", ".ppt", ".ppsx", ".pps", ".pptm", ".odp"}
IMAGE_EXT = {".heic", ".heif", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff", ".gif"}
SUPPORTED_EXT = PDF_EXT | POWERPOINT_EXT | IMAGE_EXT
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3  # MsoAutomationSecurity: disable all macros
EXPLORER = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "explorer.exe"

# Windowed (no-console) builds have no stdout/stderr.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")


class Cancelled(Exception):
    pass


@dataclass
class Options:
    fmt: str = "JPEG"     # key of OUTPUT_FORMATS
    quality: int = 90     # JPEG quality 1-100
    dpi: int = 200        # render resolution for PDF and PowerPoint pages
    subfolder: bool = False  # put the pages of a multi-page file into their own folder


# ---------- page sources: each yields (index, count, PIL image) ----------
def pages_pdf(src, opts):
    pdf = pdfium.PdfDocument(str(src))
    try:
        count = len(pdf)
        for i in range(count):
            page = pdf[i]
            try:
                img = page.render(scale=opts.dpi / 72).to_pil()
            finally:
                page.close()
            yield i, count, img
    finally:
        pdf.close()


def pages_powerpoint(src, opts):
    """Export slides with the installed PowerPoint (COM). Needs Microsoft PowerPoint."""
    import pythoncom
    import pywintypes
    import win32com.client

    pythoncom.CoInitialize()
    try:
        try:
            win32com.client.GetActiveObject("PowerPoint.Application")
            started_here = False  # the user's own PowerPoint: never quit it
        except pywintypes.com_error:
            started_here = True
        try:
            app = win32com.client.Dispatch("PowerPoint.Application")
        except pywintypes.com_error:
            raise RuntimeError("Microsoft PowerPoint is not installed") from None
        old_security = pres = None
        try:
            old_security = app.AutomationSecurity
            app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE  # no macros from untrusted files
            pres = app.Presentations.Open(str(src), ReadOnly=True, Untitled=False, WithWindow=False)
            width = round(pres.PageSetup.SlideWidth / 72 * opts.dpi)
            height = round(pres.PageSetup.SlideHeight / 72 * opts.dpi)
            count = pres.Slides.Count
            with tempfile.TemporaryDirectory(prefix="MediaConverter-") as tmp:
                for i in range(count):
                    png = Path(tmp) / f"{i}.png"
                    # PNG is lossless; the final JPEG quality is then set by save_image().
                    pres.Slides(i + 1).Export(str(png), "PNG", width, height)
                    with Image.open(png) as img:
                        img.load()
                        yield i, count, img.copy()
        finally:
            try:
                if pres is not None:
                    pres.Close()
                if old_security is not None:
                    app.AutomationSecurity = old_security
            finally:
                try:
                    if started_here and app.Presentations.Count == 0:
                        app.Quit()
                finally:
                    del pres, app  # release COM references before CoUninitialize
    finally:
        pythoncom.CoUninitialize()


def pages_image(src, _opts):
    with Image.open(src) as img:
        count = getattr(img, "n_frames", 1) if img.format == "TIFF" else 1
        for i in range(count):
            img.seek(i)
            yield i, count, ImageOps.exif_transpose(img.copy())


def page_source(src):
    ext = src.suffix.lower()
    if ext in PDF_EXT:
        return pages_pdf
    if ext in POWERPOINT_EXT:
        return pages_powerpoint
    if ext in IMAGE_EXT:
        return pages_image
    raise ValueError(f"Unsupported file type: {ext}")


# ---------- output ----------
def output_path(src, out_dir, index, count, ext):
    """Return the target file path for page `index` (0-based) of `count` pages of `src`.

    src: Path of the source file. out_dir: Path of the target folder (exists).
    ext: target extension with dot, e.g. ".jpg".
    """
    stem = src.stem
    if count and count > 1:
        width = max(2, len(str(count)))  # zero-pad so pages sort in order in Explorer
        stem = f"{stem}_{index + 1:0{width}d}"
    dest = out_dir / f"{stem}{ext}"
    n = 1
    while dest.exists():  # never overwrite the source or an earlier result
        dest = out_dir / f"{stem} ({n}){ext}"
        n += 1
    return dest


PNG_MODES = {"1", "L", "LA", "I", "I;16", "P", "RGB", "RGBA"}


def save_image(img, dest, fmt, quality):
    # Keep the colour profile (iPhone photos are Display P3) and EXIF; conversions below drop img.info.
    kwargs = {k: v for k in ("icc_profile", "exif") if (v := img.info.get(k))}
    if img.mode not in ("RGB", "RGBA", "P"):
        kwargs.pop("icc_profile", None)  # a CMYK or gray profile is wrong after conversion to RGB
    has_alpha = "A" in img.getbands() or (img.mode == "P" and "transparency" in img.info)
    if fmt == "JPEG":
        if has_alpha:
            rgba = img.convert("RGBA")
            img = Image.new("RGB", rgba.size, "white")  # JPEG has no transparency
            img.paste(rgba, mask=rgba.getchannel("A"))
        elif img.mode != "RGB":
            img = img.convert("RGB")
        img.save(dest, "JPEG", quality=quality, optimize=True, **kwargs)
    else:
        if img.mode not in PNG_MODES:  # e.g. CMYK JPEG/TIFF
            img = img.convert("RGBA" if has_alpha else "RGB")
        img.save(dest, "PNG", optimize=True, **kwargs)


def page_folder(src, out_dir):
    """Create and return a folder for the pages of `src`, named like the file.

    An existing empty folder is reused; an existing file or non-empty folder
    gets a new name ("report (1)") so earlier results stay separate.
    """
    folder = out_dir / src.stem
    n = 1
    def usable(f):  # an empty real folder; never follow a link or junction elsewhere
        return f.is_dir() and not f.is_symlink() and not os.path.isjunction(f) and not any(f.iterdir())

    while folder.exists() and not usable(folder):
        folder = out_dir / f"{src.stem} ({n})"
        n += 1
    folder.mkdir(exist_ok=True)
    return folder


def convert_file(src, out_dir, opts, cancel, on_page=None):
    """Convert one file. Return the list of written paths."""
    ext = OUTPUT_FORMATS[opts.fmt]
    written = []
    pages = page_source(src)(src, opts)
    try:
        for index, count, img in pages:
            if cancel.is_set():
                raise Cancelled
            if index == 0 and opts.subfolder and count > 1:
                out_dir = page_folder(src, out_dir)
            dest = output_path(src, out_dir, index, count, ext)
            save_image(img, dest, opts.fmt, opts.quality)
            written.append(dest)
            if on_page:
                on_page(index + 1, count)
    finally:
        pages.close()  # runs the source's cleanup (close PDF / PowerPoint) in this thread
    if not written:
        raise RuntimeError("The file has no pages")
    return written


# ---------- settings ----------
def load_settings():
    try:
        data = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}
    if not isinstance(data, dict):
        return {}
    for key in ("save_beside_source", "subfolder_per_file"):  # BooleanVar needs a real bool
        if key in data and not isinstance(data[key], bool):
            del data[key]
    return data


def save_settings(data):
    try:
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        CONFIG_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")
    except OSError:
        pass


def default_output_dir():
    pictures = Path.home() / "Pictures"
    return str(pictures if pictures.exists() else Path.home())


def clean_error(e):
    msg = getattr(e, "strerror", None) or str(e) or type(e).__name__
    return msg.replace("\r", " ").replace("\n", " ")[:160]


# ---------- GUI ----------
BaseWindow = (ctk.CTk, TkinterDnD.DnDWrapper) if TkinterDnD else (ctk.CTk,)


class App(*BaseWindow):
    def __init__(self):
        super().__init__()
        self.dnd = False
        if TkinterDnD:
            try:
                self.TkdndVersion = TkinterDnD._require(self)
                self.dnd = True
            except Exception:
                pass
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")

        self.title(APP_NAME)
        self.geometry("680x620")
        self.minsize(600, 600)
        icon = BUNDLE_DIR / "icon.ico"
        if icon.exists() and os.name == "nt":
            self.after(250, lambda: self.iconbitmap(str(icon)))  # CTk resets the icon at startup

        self.settings = load_settings()
        self.files = []
        self.events = queue.Queue()
        self.busy = False
        self.closing = False
        self.cancel_flag = threading.Event()
        self.last_file = None

        self._build_ui()
        self.after(100, self._poll_events)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        pad = {"padx": 20}

        ctk.CTkLabel(self, text=APP_NAME, font=ctk.CTkFont(size=24, weight="bold")).grid(
            row=0, column=0, sticky="w", pady=(18, 10), **pad)

        # File buttons
        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.grid(row=1, column=0, sticky="ew", **pad)
        btn_row.grid_columnconfigure(3, weight=1)
        self.add_btn = ctk.CTkButton(btn_row, text="Add files…", width=110, height=34,
                                     command=self._add_files)
        self.add_btn.grid(row=0, column=0)
        self.folder_btn = ctk.CTkButton(btn_row, text="Add folder…", width=110, height=34,
                                        command=self._add_folder)
        self.folder_btn.grid(row=0, column=1, padx=(8, 0))
        self.clear_btn = ctk.CTkButton(btn_row, text="Clear", width=70, height=34, fg_color="gray40",
                                       hover_color="gray30", command=self._clear)
        self.clear_btn.grid(row=0, column=2, padx=(8, 0))
        self.count_label = ctk.CTkLabel(btn_row, text="", anchor="e", text_color="gray55")
        self.count_label.grid(row=0, column=3, sticky="e")

        # File list
        self.file_box = ctk.CTkTextbox(self, corner_radius=12, wrap="none",
                                       font=ctk.CTkFont(size=13))
        self.file_box.grid(row=2, column=0, sticky="nsew", pady=12, **pad)
        if self.dnd:
            self.file_box.drop_target_register(DND_FILES)
            self.file_box.dnd_bind("<<Drop>>", self._on_drop)

        # Options
        opts = ctk.CTkFrame(self, fg_color="transparent")
        opts.grid(row=3, column=0, sticky="ew", **pad)
        for c in range(3):
            opts.grid_columnconfigure(c, weight=1, uniform="opt")
        ctk.CTkLabel(opts, text="Output format", anchor="w").grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(opts, text="JPEG quality", anchor="w").grid(row=0, column=1, sticky="w", padx=(10, 0))
        ctk.CTkLabel(opts, text="PDF / slide resolution (DPI)", anchor="w").grid(
            row=0, column=2, sticky="w", padx=(10, 0))

        self.format_var = ctk.StringVar(value=self._setting("format", "JPEG", OUTPUT_FORMATS))
        ctk.CTkSegmentedButton(opts, values=list(OUTPUT_FORMATS), variable=self.format_var, height=34,
                               command=lambda _v: self._update_states()).grid(row=1, column=0, sticky="ew")
        self.quality_var = ctk.StringVar(value=self._setting("quality", "90", QUALITY_CHOICES))
        self.quality_menu = ctk.CTkOptionMenu(opts, values=QUALITY_CHOICES, variable=self.quality_var,
                                              height=34)
        self.quality_menu.grid(row=1, column=1, sticky="ew", padx=(10, 0))
        self.dpi_var = ctk.StringVar(value=self._setting("dpi", "200", DPI_CHOICES))
        self.dpi_menu = ctk.CTkOptionMenu(opts, values=DPI_CHOICES, variable=self.dpi_var, height=34)
        self.dpi_menu.grid(row=1, column=2, sticky="ew", padx=(10, 0))

        # Save location
        check_row = ctk.CTkFrame(self, fg_color="transparent")
        check_row.grid(row=4, column=0, sticky="ew", pady=(14, 6), **pad)
        self.beside_var = ctk.BooleanVar(value=self.settings.get("save_beside_source", True))
        ctk.CTkCheckBox(check_row, text="Save next to the source file", variable=self.beside_var,
                        command=self._update_states, checkbox_width=20, checkbox_height=20).grid(
            row=0, column=0, sticky="w")
        self.subfolder_var = ctk.BooleanVar(value=self.settings.get("subfolder_per_file", False))
        ctk.CTkCheckBox(check_row, text="Folder per multi-page file", variable=self.subfolder_var,
                        checkbox_width=20, checkbox_height=20).grid(row=0, column=1, sticky="w", padx=(24, 0))
        save_row = ctk.CTkFrame(self, fg_color="transparent")
        save_row.grid(row=5, column=0, sticky="ew", **pad)
        save_row.grid_columnconfigure(0, weight=1)
        saved_dir = self.settings.get("save_dir")
        saved_dir = saved_dir if isinstance(saved_dir, str) else None
        self.dir_var = ctk.StringVar(value=saved_dir if saved_dir and Path(saved_dir).is_dir()
                                     else default_output_dir())
        self.dir_entry = ctk.CTkEntry(save_row, textvariable=self.dir_var, height=34)
        self.dir_entry.grid(row=0, column=0, sticky="ew")
        self.browse_btn = ctk.CTkButton(save_row, text="Browse…", width=90, height=34,
                                        command=self._browse)
        self.browse_btn.grid(row=0, column=1, padx=(8, 0))

        # Convert + progress
        self.convert_btn = ctk.CTkButton(self, text="Convert", height=44,
                                         font=ctk.CTkFont(size=16, weight="bold"),
                                         command=self._convert_or_cancel)
        self.convert_btn.grid(row=6, column=0, sticky="ew", pady=(16, 10), **pad)
        self.progress = ctk.CTkProgressBar(self, height=10)
        self.progress.set(0)
        self.progress.grid(row=7, column=0, sticky="ew", **pad)

        status_row = ctk.CTkFrame(self, fg_color="transparent")
        status_row.grid(row=8, column=0, sticky="ew", pady=(6, 16), **pad)
        status_row.grid_columnconfigure(0, weight=1)
        self.status_label = ctk.CTkLabel(status_row, text="Ready", anchor="w", text_color="gray55")
        self.status_label.grid(row=0, column=0, sticky="ew")
        self.open_btn = ctk.CTkButton(status_row, text="Open folder", width=100, height=28,
                                      fg_color="gray40", hover_color="gray30", command=self._open_folder)
        self.open_btn.grid(row=0, column=1, padx=(8, 0))

        self._refresh_list()
        self._update_states()

    def _setting(self, key, default, allowed):
        value = str(self.settings.get(key, default))
        return value if value in allowed else default

    def _set_status(self, text, color="gray55"):
        self.status_label.configure(text=text, text_color=color)

    def _update_states(self):
        idle = "disabled" if self.busy else "normal"
        for w in (self.add_btn, self.folder_btn, self.clear_btn, self.dpi_menu):
            w.configure(state=idle)
        self.quality_menu.configure(state="normal" if not self.busy and self.format_var.get() == "JPEG"
                                    else "disabled")
        own_dir = "disabled" if self.busy or self.beside_var.get() else "normal"
        self.dir_entry.configure(state=own_dir)
        self.browse_btn.configure(state=own_dir)
        self.convert_btn.configure(text="Cancel" if self.busy else "Convert",
                                   fg_color="#c0392b" if self.busy else ctk.ThemeManager.theme["CTkButton"]["fg_color"])

    # ---------- file list ----------
    def _add_paths(self, paths):
        known = {p.resolve() for p in self.files}
        skipped = 0
        for raw in paths:
            p = Path(raw)
            candidates = sorted(p.iterdir()) if p.is_dir() else [p]
            for f in candidates:
                if not f.is_file():
                    continue
                if f.suffix.lower() not in SUPPORTED_EXT:
                    skipped += 1
                    continue
                if f.resolve() not in known:
                    known.add(f.resolve())
                    self.files.append(f)
        self._refresh_list()
        if skipped:
            self._set_status(f"Skipped {skipped} unsupported file(s).", "#e67e22")

    def _refresh_list(self):
        self.file_box.configure(state="normal")
        self.file_box.delete("1.0", "end")
        if self.files:
            self.file_box.insert("end", "\n".join(str(f) for f in self.files))
        else:
            hint = "Drop files or folders here, or use Add files…" if self.dnd else "Use Add files…"
            self.file_box.insert("end", f"{hint}\n\nSupported: PDF, PowerPoint, HEIC, PNG, JPG, WEBP, BMP, TIFF, GIF")
        self.file_box.configure(state="disabled")
        self.count_label.configure(text=f"{len(self.files)} file(s)" if self.files else "")

    def _add_files(self):
        patterns = " ".join(f"*{e}" for e in sorted(SUPPORTED_EXT))
        paths = filedialog.askopenfilenames(title="Choose files to convert",
                                            filetypes=[("Supported files", patterns), ("All files", "*.*")])
        self._add_paths(paths)

    def _add_folder(self):
        path = filedialog.askdirectory(title="Choose a folder with files to convert")
        if path:
            self._add_paths([path])

    def _on_drop(self, event):
        if not self.busy:
            self._add_paths(self.tk.splitlist(event.data))

    def _clear(self):
        self.files.clear()
        self.progress.set(0)
        self._refresh_list()
        self._set_status("Ready")

    def _browse(self):
        path = filedialog.askdirectory(initialdir=self.dir_var.get() or default_output_dir(),
                                       title="Choose save location")
        if path:
            self.dir_var.set(os.path.normpath(path))
            self._persist()

    def _open_folder(self):
        if self.last_file and Path(self.last_file).exists():
            # Full path: never start an explorer.exe planted next to this exe or in the working folder.
            subprocess.Popen(f'"{EXPLORER}" /select,"{os.path.normpath(self.last_file)}"')
        elif not self.beside_var.get() and Path(self.dir_var.get()).is_dir():
            os.startfile(self.dir_var.get())

    def _persist(self):
        self.settings.update(format=self.format_var.get(), quality=self.quality_var.get(),
                             dpi=self.dpi_var.get(), save_beside_source=bool(self.beside_var.get()),
                             subfolder_per_file=bool(self.subfolder_var.get()), save_dir=self.dir_var.get())
        save_settings(self.settings)

    # ---------- conversion ----------
    def _convert_or_cancel(self):
        if self.busy:
            self.cancel_flag.set()
            self._set_status("Cancelling…")
            return
        if not self.files:
            self._set_status("Add files first.", "#e67e22")
            return
        out_dir = None
        if not self.beside_var.get():
            out_dir = Path(self.dir_var.get())
            try:
                out_dir.mkdir(parents=True, exist_ok=True)
            except OSError as e:
                self._set_status(f"Cannot use save location: {clean_error(e)}", "#e74c3c")
                return
        self._persist()
        opts = Options(fmt=self.format_var.get(), quality=int(self.quality_var.get()),
                       dpi=int(self.dpi_var.get()), subfolder=bool(self.subfolder_var.get()))
        self.busy = True
        self.cancel_flag.clear()
        self.last_file = None
        self.progress.set(0)
        self._update_states()
        threading.Thread(target=self._convert_worker, args=(list(self.files), out_dir, opts),
                         daemon=True).start()

    def _convert_worker(self, files, out_dir, opts):
        ok, failed, errors, last = 0, 0, [], None
        total = len(files)
        for n, src in enumerate(files):
            def on_page(page, count, n=n, src=src):
                self.events.put(("progress", (n + page / count) / total,
                                 f"{src.name}: page {page} of {count}  ({n + 1}/{total})"))
            self.events.put(("progress", n / total, f"{src.name}  ({n + 1}/{total})"))
            try:
                written = convert_file(src, out_dir or src.parent, opts, self.cancel_flag, on_page)
                ok += 1
                last = written[-1] if written else last
            except Cancelled:
                self.events.put(("cancelled", last))
                return
            except Exception as e:  # one bad file must not stop the batch
                failed += 1
                errors.append(f"{src.name}: {clean_error(e)}")
        self.events.put(("done", ok, failed, errors, last))

    def _poll_events(self):
        try:
            while True:
                ev = self.events.get_nowait()
                kind = ev[0]
                if kind == "progress":
                    self.progress.set(ev[1])
                    self._set_status(ev[2])
                elif kind == "cancelled":
                    self._finish(ev[1])
                    self._set_status("Conversion cancelled.", "#e67e22")
                elif kind == "done":
                    _, ok, failed, errors, last = ev
                    self._finish(last)
                    self.progress.set(1.0)
                    if failed:
                        self._set_status(f"{ok} converted, {failed} failed. {errors[0]}", "#e74c3c")
                    else:
                        self._set_status(f"✔ Converted {ok} file(s).", "#27ae60")
        except queue.Empty:
            pass
        if self.closing and not self.busy:  # the worker has stopped: close now
            self.destroy()
            return
        self.after(100, self._poll_events)

    def _finish(self, last):
        self.busy = False
        self.last_file = last
        self._update_states()

    def _on_close(self):
        self._persist()
        if not self.busy:
            self.destroy()
            return
        # Let the worker stop first, so PowerPoint and temp files are closed; _finish() then destroys.
        self.closing = True
        self.cancel_flag.set()
        self._set_status("Closing…")
        self.after(15000, self.destroy)  # fallback if the worker hangs


if __name__ == "__main__":
    App().mainloop()
