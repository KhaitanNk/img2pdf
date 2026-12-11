"""Document support for IMG2PDF: converts files to PDF and stamps PDF pages.

Office formats are converted by Microsoft Office (Windows) or, failing that,
LibreOffice. Pages stay real PDF pages, so their text remains sharp and searchable,
except in black & white mode, which turns each page into a 1-bit picture.
"""
import base64
import io
import os
import shutil
import subprocess
import sys

import pypdfium2
from PIL import Image, ImageChops, ImageFilter
from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.generic import NameObject, NumberObject
from reportlab import rl_config
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFError, TTFont
from reportlab.pdfgen import canvas

rl_config.useA85 = 0  # ASCII encoding would make embedded JPEGs 25% bigger

WORD_EXT = {".docx", ".doc", ".docm", ".rtf", ".odt", ".txt"}
EXCEL_EXT = {".xlsx", ".xls", ".xlsm", ".xlsb", ".ods", ".csv"}
PPT_EXT = {".pptx", ".ppt", ".pptm", ".ppsx", ".pps", ".odp"}
OFFICE_EXT = WORD_EXT | EXCEL_EXT | PPT_EXT
DOC_EXT = OFFICE_EXT | {".pdf"}
TIMEOUT = 300  # seconds per file
BW_DPI = 300
BW_MAX_SIDE = 7000  # px, keeps poster-sized pages from exhausting memory

# Macros are disabled (AutomationSecurity 3). The dummy passwords make protected
# files fail with an error instead of waiting forever on a hidden password prompt.
_PS_WORD = """
$app = New-Object -ComObject Word.Application
$app.DisplayAlerts = 0
$app.AutomationSecurity = 3
$doc = $app.Documents.Open($src, $false, $true, $false, 'x')
$doc.ExportAsFixedFormat($dst, 17)
"""
# Sheets with no fit-to-page setting of their own are fitted to one page wide.
# Sheets without a saved paper size take the default printer's, e.g. a receipt roll;
# sizes above 118 are such printer-specific ones, so use A4 (9) instead.
_PS_EXCEL = """
$app = New-Object -ComObject Excel.Application
$app.DisplayAlerts = $false
$app.AutomationSecurity = 3
$doc = $app.Workbooks.Open($src, 0, $true, [Type]::Missing, 'x')
foreach ($s in $doc.Worksheets) {
  try { if ($s.PageSetup.PaperSize -gt 118) { $s.PageSetup.PaperSize = 9 } } catch {}
  try {
    if ($s.PageSetup.Zoom -ne $false) {
      $s.PageSetup.Zoom = $false
      $s.PageSetup.FitToPagesWide = 1
      $s.PageSetup.FitToPagesTall = $false
    }
  } catch {}
}
$doc.ExportAsFixedFormat(0, $dst)
"""
_PS_PPT = """
$app = New-Object -ComObject PowerPoint.Application
$app.AutomationSecurity = 3
$doc = $app.Presentations.Open($src, -1, 0, 0)
$doc.SaveAs($dst, 32)
"""
# PowerPoint shares one process with the user, so only quit it if nothing else is open.
_PS_WRAPPER = """
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding $false
$src = $env:IMG2PDF_SRC; $dst = $env:IMG2PDF_DST
$app = $null; $doc = $null; $code = 0
try { %s } catch { [Console]::Out.Write($_.Exception.Message); $code = 1 }
finally {
  try { if ($doc) { %s } } catch {}
  try { if ($app) { %s } } catch {}
}
exit $code
"""


def is_document(path):
    return os.path.splitext(path)[1].lower() in DOC_EXT


def _office_app(ext):
    if ext in WORD_EXT:
        return "Word.Application", _PS_WORD, "$doc.Close(0)", "$app.Quit()"
    if ext in EXCEL_EXT:
        return "Excel.Application", _PS_EXCEL, "$doc.Close($false)", "$app.Quit()"
    return ("PowerPoint.Application", _PS_PPT, "$doc.Close()",
            "if ($app.Presentations.Count -eq 0) { $app.Quit() }")


def _has_office(prog_id):
    if sys.platform != "win32":
        return False
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id + r"\CLSID"))
        return True
    except OSError:
        return False


def _find_libreoffice():
    candidates = [shutil.which("soffice"), shutil.which("libreoffice"),
                  r"C:\Program Files\LibreOffice\program\soffice.exe",
                  r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                  "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    return next((c for c in candidates if c and os.path.exists(c)), None)


def _run(cmd, env=None):
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        return subprocess.run(cmd, env=env, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE, timeout=TIMEOUT, creationflags=flags)
    except subprocess.TimeoutExpired:
        raise RuntimeError(f"Conversion took longer than {TIMEOUT // 60} minutes.")


def _normalise_text(src, workdir):
    """Copy a text/CSV file as UTF-8 with BOM, which Office detects reliably."""
    with open(src, "rb") as f:
        data = f.read()
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = data.decode("utf-16")
    else:
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = data.decode("cp1252", errors="replace")
    copy = os.path.join(workdir, "input" + os.path.splitext(src)[1].lower())
    with open(copy, "w", encoding="utf-8-sig", newline="") as f:
        f.write(text)
    return copy


def to_pdf(src, workdir):
    """Return the path of a PDF version of src. workdir must be unique to this file."""
    src = os.path.abspath(src)
    ext = os.path.splitext(src)[1].lower()
    if ext == ".pdf":
        return src
    if ext in (".txt", ".csv"):
        src = _normalise_text(src, workdir)

    prog_id, script, close, quit_ = _office_app(ext)
    if _has_office(prog_id):
        dst = os.path.join(workdir, "converted.pdf")
        code = base64.b64encode((_PS_WRAPPER % (script, close, quit_)).encode("utf-16-le")).decode()
        result = _run(["powershell", "-NoProfile", "-NonInteractive", "-EncodedCommand", code],
                      env={**os.environ, "IMG2PDF_SRC": src, "IMG2PDF_DST": os.path.abspath(dst)})
    else:
        soffice = _find_libreoffice()
        if not soffice:
            raise RuntimeError("Converting this file needs Microsoft Office or LibreOffice installed.")
        dst = os.path.join(workdir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
        result = _run([soffice, "--headless", "--convert-to", "pdf", "--outdir", workdir, src])
    if result.returncode or not os.path.exists(dst):
        detail = (result.stdout or result.stderr).decode("utf-8", "replace").strip()
        raise RuntimeError(detail or "Conversion failed.")
    return dst


def open_pdf(path):
    reader = PdfReader(path)
    if reader.is_encrypted and not reader.decrypt(""):
        raise RuntimeError("This PDF is password protected.")
    return reader


def _font():
    for name, file in (("Arial", "arial.ttf"), ("DejaVuSans", "DejaVuSans.ttf")):
        if name in pdfmetrics.getRegisteredFontNames():
            return name
        try:
            pdfmetrics.registerFont(TTFont(name, file))
            return name
        except (TTFError, OSError):
            continue
    return "Helvetica"


def _number(c, w, h, text, pos, size_pct):
    font, size = _font(), max(6, h * size_pct / 100)
    margin = size * 1.2
    tw = pdfmetrics.stringWidth(text, font, size)
    x = margin if "left" in pos else w - margin - tw if "right" in pos else (w - tw) / 2
    ascent, descent = pdfmetrics.getAscentDescent(font, size)
    y = h - margin - ascent if pos.startswith("Top") else margin - descent
    c.setFont(font, size)
    c.setStrokeColorRGB(1, 1, 1)
    c.setLineWidth(size / 7.5)
    c.setLineJoin(1)
    c.drawString(x, y, text, mode=1)  # white outline, then the text itself
    c.setFillColorRGB(40 / 255, 40 / 255, 40 / 255)
    c.drawString(x, y, text, mode=0)


def _watermark(c, w, h, text, pos, opacity, size_pct, color):
    font, size = _font(), max(6, h * size_pct / 100)
    tw = pdfmetrics.stringWidth(text, font, size)
    ascent, descent = pdfmetrics.getAscentDescent(font, size)
    c.setFillColorRGB(*(v / 255 for v in color))
    c.setFillAlpha(opacity / 100)

    def stamp(cx, cy, angle):
        c.saveState()
        c.translate(cx, cy)
        c.rotate(angle)
        c.setFont(font, size)
        c.drawString(-tw / 2, -(ascent + descent) / 2, text)
        c.restoreState()

    if pos == "Tiled":
        step_x, step_y = (tw + size) * 1.15, (tw / 2 + size) * 1.8
        y, row = h, 0
        while y > -step_y:
            x = -(row % 2) * step_x / 2
            while x < w + step_x:
                stamp(x, y, 30)
                x += step_x
            y, row = y - step_y, row + 1
    elif pos == "Bottom right":
        stamp(w - 10 - tw / 2, 10 + size / 2, 0)
    elif pos == "Top left":
        stamp(10 + tw / 2, h - 10 - size / 2, 0)
    else:
        stamp(w / 2, h / 2, 35 if "diagonal" in pos else 0)


def to_black_white(img):
    """Return a 1-bit copy of img, judging each area against its local background.

    Comparing with the brightest nearby tone keeps unevenly lit photos of paper
    readable, where one threshold for the whole page would blacken the shadows.
    """
    grey = img.convert("L")
    small = grey.copy()
    small.thumbnail((200, 200))
    background = small.filter(ImageFilter.MaxFilter(9)).filter(ImageFilter.GaussianBlur(4))
    limit = background.point(lambda v: int(max(v, 90) * 0.65)).resize(grey.size, Image.BILINEAR)
    return ImageChops.subtract(grey, limit).point(lambda v: 255 if v else 0, "1")


def _grey_images(page, quality, max_dim, done):
    """Recompress a page's pictures as grey JPEGs wherever that makes them smaller."""
    for key in page.images.keys():
        try:
            image = page.images[key]
            ref = image.indirect_reference
            if ref is None or ref.idnum in done:
                continue
            done.add(ref.idnum)
            obj = ref.get_object()
            # /Decode and colour-key /Mask depend on the original colour values,
            # and pypdf misreads 16-bit samples.
            if obj.get("/BitsPerComponent") == 16 or "/Decode" in obj or obj.get("/ImageMask"):
                continue
            if isinstance(obj.get("/Mask"), list):
                continue
            picture = image.image
            if picture is None or picture.mode in ("1", "CMYK"):
                continue
            picture = picture.convert("RGB").convert("L")  # via RGB to drop any alpha; /SMask keeps it
            if max_dim and max(picture.size) > max_dim:
                picture.thumbnail((max_dim, max_dim), Image.LANCZOS)
            buf = io.BytesIO()
            picture.save(buf, "JPEG", quality=quality, optimize=True)
        except Exception:
            continue  # unusual image format: leave it, the grey overlay still applies
        if buf.tell() >= len(obj._data):
            continue
        obj._data = buf.getvalue()
        obj.pop("/DecodeParms", None)
        obj[NameObject("/Filter")] = NameObject("/DCTDecode")
        obj[NameObject("/ColorSpace")] = NameObject("/DeviceGray")
        obj[NameObject("/BitsPerComponent")] = NumberObject(8)
        obj[NameObject("/Width")] = NumberObject(picture.width)
        obj[NameObject("/Height")] = NumberObject(picture.height)


class PdfBuilder:
    """Collects image pages and document pages, in order, into one PDF."""

    def __init__(self):
        self.writer = PdfWriter()

    def add_image(self, jpeg, width_pt, height_pt):
        """Add a JPEG as a full page, embedding its bytes without recompressing."""
        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=(width_pt, height_pt))
        c.drawImage(ImageReader(io.BytesIO(jpeg)), 0, 0, width_pt, height_pt)
        c.save()
        self.writer.append(PdfReader(buf))

    def add_black_white(self, img, width_pt, height_pt, label=None, number=None, watermark=None):
        """Add img as a full 1-bit page (Pillow stores these with fax compression).

        The stamps go on top: a faint watermark would vanish in black & white.
        """
        buf = io.BytesIO()
        to_black_white(img).save(buf, "PDF", resolution=72)
        first = len(self.writer.pages)
        self.writer.append(PdfReader(buf))
        page = self.writer.pages[first]
        page.scale_to(width_pt, height_pt)
        self._stamp([page], None if label is None else [label], number, watermark, grey=True)

    def add_document(self, reader, labels=None, number=None, watermark=None, grey=None):
        """Add every page of reader. labels: one page-number text per page.

        grey: None to keep colours, or a dict of quality and max_dim for the pictures.
        """
        first = len(self.writer.pages)
        self.writer.append(reader)
        pages = [self.writer.pages[i] for i in range(first, len(self.writer.pages))]
        if grey:
            done = set()
            for page in pages:
                _grey_images(page, done=done, **grey)
        self._stamp(pages, labels, number, watermark, grey=bool(grey))

    def add_document_black_white(self, path, labels=None, number=None, watermark=None):
        """Add every page of the PDF at path as a 1-bit picture."""
        with pypdfium2.PdfDocument(path) as pdf:
            for i in range(len(pdf)):
                page = pdf[i]
                w, h = page.get_size()
                scale = min(BW_DPI / 72, BW_MAX_SIDE / max(w, h))
                img = page.render(scale=scale, grayscale=True).to_pil()
                self.add_black_white(img, w, h, labels[i] if labels else None, number, watermark)

    def _stamp(self, pages, labels, number, watermark, grey):
        if labels is None and watermark is None and not grey:
            return
        buf = io.BytesIO()
        c = canvas.Canvas(buf)
        for i, page in enumerate(pages):
            if page.rotation:
                page.transfer_rotation_to_content()
            w, h = float(page.cropbox.width), float(page.cropbox.height)
            c.setPageSize((w, h))
            if watermark:
                c.saveState()
                _watermark(c, w, h, **watermark)
                c.restoreState()
            if labels:
                _number(c, w, h, labels[i], **number)
            if grey:
                # White in "Color" blend mode removes the colour of everything below it
                # but keeps its brightness, so text and drawings need no rewriting.
                c.saveState()
                c.setBlendMode("Color")
                c.setFillColorRGB(1, 1, 1)
                c.rect(0, 0, w, h, stroke=0, fill=1)
                c.restoreState()
            c.showPage()
        c.save()
        for page, overlay in zip(pages, PdfReader(buf).pages):
            move = Transformation().translate(float(page.cropbox.left), float(page.cropbox.bottom))
            page.merge_transformed_page(overlay, move)

    def save(self, out):
        self.writer.write(out)
        self.writer.close()
