"""IMG2PDF - desktop app that combines images and documents into a compressed PDF.

Accepts images, PDF, Word, Excel, PowerPoint, OpenDocument, RTF, TXT and CSV files.
Features: reorder files, JPEG compression + max-size downscaling,
greyscale or black & white output,
custom page numbering (start number, position, format), user watermark.
Requires: pip install -r requirements.txt
Office files also need Microsoft Office or LibreOffice installed.
"""
import io
import os
import queue
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pypdfium2
from PIL import Image, ImageDraw, ImageFont, ImageOps, ImageTk

import documents

PAGE_SIZES = {"A4": (2480, 3508), "Letter": (2550, 3300), "Fit to image": None}  # 300 dpi
COLOUR_MODES = ["Colour", "Greyscale", "Black & white"]
POSITIONS = ["Bottom center", "Bottom right", "Bottom left", "Top center", "Top right", "Top left"]
WM_POSITIONS = ["Center (diagonal)", "Center", "Bottom right", "Top left", "Tiled"]


def _patterns(exts):
    return " ".join("*" + e for e in sorted(exts))


IMAGE_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}
FILETYPES = [("All supported files", _patterns(IMAGE_EXT | documents.DOC_EXT)),
             ("Images", _patterns(IMAGE_EXT)),
             ("PDF", "*.pdf"),
             ("Word and text", _patterns(documents.WORD_EXT)),
             ("Spreadsheets", _patterns(documents.EXCEL_EXT)),
             ("Presentations", _patterns(documents.PPT_EXT)),
             ("All files", "*.*")]


def get_font(size):
    for name in ("arial.ttf", "DejaVuSans.ttf", "Helvetica.ttc"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default(size)


def anchor_xy(pos, w, h, margin):
    horiz = "left" if "left" in pos else "right" if "right" in pos else "center"
    vert = "top" if pos.startswith("Top") else "bottom"
    x = {"left": margin, "center": w // 2, "right": w - margin}[horiz]
    y = margin if vert == "top" else h - margin
    anchor = {"left": "l", "center": "m", "right": "r"}[horiz] + ("t" if vert == "top" else "b")
    return x, y, anchor


def draw_page_number(img, text, pos, size_pct):
    draw = ImageDraw.Draw(img)
    size = max(12, int(img.height * size_pct / 100))
    x, y, anchor = anchor_xy(pos, img.width, img.height, int(size * 1.2))
    draw.text((x, y), text, font=get_font(size), fill=(40, 40, 40), anchor=anchor,
              stroke_width=max(1, size // 15), stroke_fill=(255, 255, 255))


def draw_watermark(img, text, pos, opacity, size_pct, color):
    layer = Image.new("RGBA", img.size, (0, 0, 0, 0))
    size = max(12, int(img.height * size_pct / 100))
    font = get_font(size)
    alpha = int(255 * opacity / 100)
    fill = color + (alpha,)

    def stamp(angle):
        bbox = ImageDraw.Draw(layer).textbbox((0, 0), text, font=font)
        tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
        tile = Image.new("RGBA", (tw + 20, th + 20), (0, 0, 0, 0))
        ImageDraw.Draw(tile).text((10 - bbox[0], 10 - bbox[1]), text, font=font, fill=fill)
        return tile.rotate(angle, expand=True, resample=Image.BICUBIC)

    if pos == "Tiled":
        tile = stamp(30)
        step_x, step_y = int(tile.width * 1.3), int(tile.height * 1.8)
        for row, y in enumerate(range(0, img.height, step_y)):
            for x in range(-(row % 2) * step_x // 2, img.width, step_x):
                layer.paste(tile, (x, y))
    else:
        tile = stamp(35 if "diagonal" in pos else 0)
        if pos.startswith("Center"):
            xy = ((img.width - tile.width) // 2, (img.height - tile.height) // 2)
        elif pos == "Bottom right":
            xy = (img.width - tile.width - 30, img.height - tile.height - 30)
        else:
            xy = (30, 30)
        layer.paste(tile, xy)  # no mask: it would apply the opacity twice
    return Image.alpha_composite(img.convert("RGBA"), layer).convert("RGB")


def fit_on_page(img, page_size):
    if page_size is None:
        return img
    pw, ph = page_size
    if img.width > img.height:
        pw, ph = ph, pw  # landscape page for landscape image
    img = ImageOps.contain(img, (pw, ph), Image.LANCZOS)
    page = Image.new("RGB", (pw, ph), "white")
    page.paste(img, ((pw - img.width) // 2, (ph - img.height) // 2))
    return page


def compress(img, quality, max_dim):
    """Return (JPEG bytes, final pixel size)."""
    if max_dim and max(img.size) > max_dim:
        img.thumbnail((max_dim, max_dim), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=quality, optimize=True)
    return buf.getvalue(), img.size


def page_label(fmt, n, total):
    try:
        return fmt.format(n=n, total=total)
    except (KeyError, IndexError, ValueError, AttributeError):
        raise ValueError("Invalid page number format. Use {n} and/or {total}.")


def load_image(path):
    """Open an image upright, with high bit-depth greyscale scaled down to 8 bits."""
    # Given a path, Pillow memory-maps uncompressed grey TIFFs and scrambles rotated
    # ones; given an open file it reads them normally.
    with open(path, "rb") as f, Image.open(f) as im:
        img = ImageOps.exif_transpose(im)
    if img.mode.startswith("I") or img.mode == "F":
        # Pillow's own conversion clips at 255, which turns most 16-bit pictures white.
        ranges = (1, 255, 65535) if img.mode == "F" else (65535,)
        img = img.convert("F")
        low, high = img.getextrema()
        fitting = [r for r in ranges if low >= 0 and high <= r]
        if fitting:
            low, high = 0, fitting[0]  # otherwise stretch the picture's own range
        scale = 255 / ((high - low) or 1)
        img = img.point(lambda v: v * scale - low * scale).convert("L")
    return img


def add_image_page(builder, path, label, opts):
    img = load_image(path)
    if img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, "white")
        bg.paste(img, mask=img.split()[3])
        img = bg
    else:
        img = img.convert("RGB")
    img = fit_on_page(img, opts["page_size"])
    if opts["colour"] == "Black & white":
        dpi = 300
        if opts["page_size"] is None:
            dpi = 150
            if opts["max_dim"]:
                img.thumbnail((opts["max_dim"], opts["max_dim"]), Image.LANCZOS)
        # Paper-sized pages ignore max_dim: 1-bit text needs the full 300 dpi and stays small.
        builder.add_black_white(img, img.width * 72 / dpi, img.height * 72 / dpi,
                                label, opts["number"], opts["watermark"])
        return
    if opts["watermark"]:
        img = draw_watermark(img, **opts["watermark"])
    if label is not None:
        draw_page_number(img, label, **opts["number"])
    if opts["colour"] == "Greyscale":
        img = img.convert("L")
    page_px, dpi = img.size, 300
    jpeg, jpeg_px = compress(img, opts["quality"], opts["max_dim"])
    if opts["page_size"] is None:
        page_px, dpi = jpeg_px, 150
    builder.add_image(jpeg, page_px[0] * 72 / dpi, page_px[1] * 72 / dpi)


def build_pdf(files, out, opts, progress=lambda step, text: None):
    """Combine files into one PDF and return its page count. Calls progress twice per file."""
    if opts["number"]:
        page_label(opts["number_format"], 1, 1)  # reject a bad format before any slow work
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        # Documents first: page numbering needs the total page count.
        readers, pdf_paths = {}, {}
        for i, path in enumerate(files):
            name = os.path.basename(path)
            progress(i, f"Reading {name}")
            if documents.is_document(path):
                workdir = os.path.join(tmp, str(i))
                os.mkdir(workdir)
                try:
                    pdf_paths[i] = documents.to_pdf(path, workdir)
                    readers[i] = documents.open_pdf(pdf_paths[i])
                    len(readers[i].pages)
                except Exception as e:
                    raise RuntimeError(f"{name}: {e}") from e
        total = sum(len(readers[i].pages) if i in readers else 1 for i in range(len(files)))
        n, last = opts["number_start"], opts["number_start"] + total - 1
        builder = documents.PdfBuilder()
        grey = dict(quality=opts["quality"], max_dim=opts["max_dim"]) if opts["colour"] == "Greyscale" else None
        for i, path in enumerate(files):
            name = os.path.basename(path)
            progress(len(files) + i, f"Adding {name}")
            count = len(readers[i].pages) if i in readers else 1
            labels = [page_label(opts["number_format"], n + k, last) for k in range(count)] if opts["number"] else None
            try:
                if i in readers and opts["colour"] == "Black & white":
                    builder.add_document_black_white(pdf_paths[i], labels, opts["number"], opts["watermark"])
                elif i in readers:
                    builder.add_document(readers[i], labels, opts["number"], opts["watermark"], grey)
                else:
                    add_image_page(builder, path, labels[0] if labels else None, opts)
            except Exception as e:
                raise RuntimeError(f"{name}: {e}") from e
            n += count
        progress(2 * len(files), "Saving PDF")
        builder.save(out)
    return total


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("IMG2PDF - Images and documents to PDF")
        self.geometry("900x660")
        self.minsize(820, 600)
        self.files = []
        self.thumb = None
        self._build()

    # ---------- UI ----------
    def _build(self):
        left = ttk.Frame(self, padding=8)
        left.pack(side="left", fill="both", expand=True)
        ttk.Label(left, text="Files (top = first in the PDF)").pack(anchor="w")
        self.listbox = tk.Listbox(left, selectmode="extended", activestyle="none")
        self.listbox.pack(fill="both", expand=True)
        self.listbox.bind("<<ListboxSelect>>", self._preview)
        btns = ttk.Frame(left)
        btns.pack(fill="x", pady=4)
        for text, cmd in [("Add files", self.add), ("Remove", self.remove), ("Move up", lambda: self.move(-1)),
                          ("Move down", lambda: self.move(1)), ("Sort by name", self.sort), ("Clear", self.clear)]:
            ttk.Button(btns, text=text, command=cmd).pack(side="left", padx=2)
        self.preview = ttk.Label(left, anchor="center", relief="sunken")
        self.preview.pack(fill="x", ipady=60)

        right = ttk.Frame(self, padding=8)
        right.pack(side="right", fill="y")

        # Compression
        box = ttk.LabelFrame(right, text="Size and colour", padding=6)
        box.pack(fill="x", pady=4)
        self.quality = tk.IntVar(value=70)
        self.maxdim = tk.IntVar(value=2000)
        self._row(box, "JPEG quality (10-95)", ttk.Spinbox(box, from_=10, to=95, textvariable=self.quality, width=6))
        self._row(box, "Max side px (0=off)", ttk.Spinbox(box, from_=0, to=10000, increment=100,
                                                         textvariable=self.maxdim, width=6))
        self.pagesize = tk.StringVar(value="A4")
        self._row(box, "Page size", ttk.Combobox(box, textvariable=self.pagesize, values=list(PAGE_SIZES),
                                                 state="readonly", width=12))
        self.colour = tk.StringVar(value=COLOUR_MODES[0])
        self._row(box, "Colour", ttk.Combobox(box, textvariable=self.colour, values=COLOUR_MODES,
                                              state="readonly", width=12))
        self.colour_hint = ttk.Label(box, wraplength=190, foreground="#555")
        self.colour_hint.pack(anchor="w")
        self.colour.trace_add("write", self._update_hint)
        self._update_hint()

        # Page numbers
        box = ttk.LabelFrame(right, text="Page numbers", padding=6)
        box.pack(fill="x", pady=4)
        self.num_on = tk.BooleanVar(value=True)
        ttk.Checkbutton(box, text="Add page numbers", variable=self.num_on).pack(anchor="w")
        self.num_start = tk.IntVar(value=1)
        self.num_fmt = tk.StringVar(value="{n}")
        self.num_pos = tk.StringVar(value=POSITIONS[0])
        self.num_size = tk.DoubleVar(value=1.5)
        self._row(box, "Start at", ttk.Spinbox(box, from_=-999, to=9999, textvariable=self.num_start, width=6))
        self._row(box, "Format ({n}, {total})", ttk.Entry(box, textvariable=self.num_fmt, width=14))
        self._row(box, "Position", ttk.Combobox(box, textvariable=self.num_pos, values=POSITIONS,
                                                state="readonly", width=12))
        self._row(box, "Size (% of height)", ttk.Spinbox(box, from_=0.5, to=6, increment=0.25,
                                                         textvariable=self.num_size, width=6))

        # Watermark
        box = ttk.LabelFrame(right, text="Watermark", padding=6)
        box.pack(fill="x", pady=4)
        self.wm_on = tk.BooleanVar(value=False)
        ttk.Checkbutton(box, text="Add watermark", variable=self.wm_on).pack(anchor="w")
        self.wm_text = tk.StringVar(value="CONFIDENTIAL")
        self.wm_pos = tk.StringVar(value=WM_POSITIONS[0])
        self.wm_opacity = tk.IntVar(value=25)
        self.wm_size = tk.DoubleVar(value=8)
        self.wm_color = (128, 128, 128)
        self._row(box, "Text", ttk.Entry(box, textvariable=self.wm_text, width=16))
        self._row(box, "Position", ttk.Combobox(box, textvariable=self.wm_pos, values=WM_POSITIONS,
                                                state="readonly", width=14))
        self._row(box, "Opacity %", ttk.Spinbox(box, from_=5, to=100, textvariable=self.wm_opacity, width=6))
        self._row(box, "Size (% of height)", ttk.Spinbox(box, from_=1, to=30, textvariable=self.wm_size, width=6))
        ttk.Button(box, text="Choose colour...", command=self._pick_colour).pack(anchor="e", pady=2)

        self.progress = ttk.Progressbar(right)
        self.progress.pack(fill="x", pady=(8, 2))
        self.status = ttk.Label(right, width=1)  # fill="x" sizes it; long names must not widen the window
        self.status.pack(fill="x")
        self.create_btn = ttk.Button(right, text="Create PDF", command=self.convert)
        self.create_btn.pack(fill="x", ipady=6)

    @staticmethod
    def _row(parent, label, widget):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=1)
        ttk.Label(row, text=label).pack(side="left")
        widget.pack(in_=row, side="right")
        widget.lift()  # the row was created later, so it would cover the widget

    def _update_hint(self, *_):
        self.colour_hint.config(text={
            "Colour": "PDF and Office pages are kept as they are.",
            "Greyscale": "Also shrinks pictures inside PDFs. Text stays searchable.",
            "Black & white": "Best for scans. Text in PDFs will not be searchable.",
        }[self.colour.get()])

    def _pick_colour(self):
        from tkinter import colorchooser
        c = colorchooser.askcolor(color="#%02x%02x%02x" % self.wm_color)[0]
        if c:
            self.wm_color = tuple(int(v) for v in c)

    # ---------- list handling ----------
    def refresh(self, select=()):
        self.listbox.delete(0, "end")
        for i, f in enumerate(self.files, 1):
            self.listbox.insert("end", f"{i}. {os.path.basename(f)}")
        for i in select:
            self.listbox.selection_set(i)

    def add(self):
        self.files += list(filedialog.askopenfilenames(filetypes=FILETYPES))
        self.refresh()

    def remove(self):
        for i in reversed(self.listbox.curselection()):
            del self.files[i]
        self.refresh()
        self._show_preview()

    def clear(self):
        self.files.clear()
        self.refresh()
        self._show_preview()

    def sort(self):
        self.files.sort(key=lambda p: os.path.basename(p).lower())
        self.refresh()

    def move(self, d):
        sel = list(self.listbox.curselection())
        if not sel or sel[0] + d < 0 or sel[-1] + d >= len(self.files):
            return
        for i in (sel if d < 0 else reversed(sel)):
            self.files[i], self.files[i + d] = self.files[i + d], self.files[i]
        self.refresh([i + d for i in sel])

    def _preview(self, _=None):
        sel = self.listbox.curselection()
        if not sel:
            return
        path = self.files[sel[0]]
        ext = os.path.splitext(path)[1].lower()
        if ext in documents.OFFICE_EXT:
            self._show_preview(text=f"{ext[1:].upper()} file - no preview")
            return
        try:
            if ext == ".pdf":
                with pypdfium2.PdfDocument(path) as pdf:
                    im = pdf[0].render(scale=0.5).to_pil()
            else:
                im = load_image(path)
            im = im.convert("RGB")
            im.thumbnail((300, 160))
            self._show_preview(ImageTk.PhotoImage(im))
        except Exception:
            self._show_preview(text="No preview available")

    def _show_preview(self, image=None, text=""):
        self.preview.config(image=image or "", text=text)
        self.thumb = image  # keep a reference or Tk drops the picture

    # ---------- conversion ----------
    def _pdf_settings(self):
        watermark = number = None
        if self.wm_on.get() and self.wm_text.get().strip():
            watermark = dict(text=self.wm_text.get(), pos=self.wm_pos.get(), opacity=self.wm_opacity.get(),
                             size_pct=self.wm_size.get(), color=self.wm_color)
        if self.num_on.get():
            number = dict(pos=self.num_pos.get(), size_pct=self.num_size.get())
        return dict(colour=self.colour.get(), quality=self.quality.get(),
                    max_dim=self.maxdim.get(), page_size=PAGE_SIZES[self.pagesize.get()],
                    number=number, number_start=self.num_start.get(), number_format=self.num_fmt.get(),
                    watermark=watermark)

    def convert(self):
        if not self.files:
            messagebox.showwarning("No files", "Add some files first.")
            return
        try:
            opts = self._pdf_settings()
        except tk.TclError as e:
            messagebox.showerror("Error", str(e))
            return
        out = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not out:
            return
        files, events = list(self.files), queue.Queue()

        def work():  # runs off the UI thread, so it only talks to Tk through the queue
            try:
                total = build_pdf(files, out, opts, lambda step, text: events.put(("progress", step, text)))
                events.put(("done", total, out))
            except Exception as e:
                events.put(("error", str(e), None))

        self.create_btn.config(state="disabled")
        self.progress.config(maximum=2 * len(files) + 1, value=0)
        threading.Thread(target=work, daemon=True).start()
        self._poll(events)

    def _poll(self, events):
        while True:
            try:
                kind, value, extra = events.get_nowait()
            except queue.Empty:
                self.after(100, self._poll, events)
                return
            if kind == "progress":
                self.progress["value"] = value
                self.status.config(text=extra if len(extra) <= 42 else extra[:39] + "...")
                continue
            self.create_btn.config(state="normal")
            self.status.config(text="")
            self.progress["value"] = 0
            if kind == "done":
                size_kb = os.path.getsize(extra) / 1024
                messagebox.showinfo("Done", f"Saved {value} page(s)\n{extra}\nSize: {size_kb:,.0f} KB")
            else:
                messagebox.showerror("Error", value)
            return


if __name__ == "__main__":
    App().mainloop()
