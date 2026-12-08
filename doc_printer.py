"""
Doc Printer - drop in files, preview them in tabs, print them double-sided.

Install:
    pip install pymupdf tkinterdnd2 pillow
    pip install pywin32            # Windows only (needed for duplex printing)

Run:
    python doc_printer.py

Supported files:
    PDF, images (png/jpg/gif/bmp/tiff/webp), txt, svg, epub, xps
    docx/xlsx/pptx/odt etc. if LibreOffice ("soffice") is installed.

Printing (the whole job is first built into ONE temporary PDF, checked, then sent):
    Windows        -> SumatraPDF if installed (sharpest, most dependable duplex);
                      otherwise built-in GDI printing through pywin32
    macOS / Linux  -> CUPS "lp" command (sides=two-sided-long-edge, etc.)
    Every job is written to ~/.doc_printer_print.log so a failed print can be diagnosed.
    "Save as PDF…" (or choosing a PDF printer) writes the same combined document to a file.
    Links dropped on a tab download into THAT tab (with progress bars, even if you switch tabs).
    Right-click a page (or its thumbnail) to delete just that page; Ctrl+Z undoes.
    "Header & footer" adds a browser-style header (date, title) and footer (address, page x/y)
    to PICTURE pages only - PDF pages are never touched.
    Images show "name.jpeg (width×height)" as the title and their web address (if they came
    from a link) in the footer.
"""

import base64
import io
import http.client
import json
import os
import queue
import re
import shutil
import socket
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
import traceback
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pymupdf  # PyMuPDF (needs version 1.24.3 or newer)

try:
    from tkinterdnd2 import DND_ALL, TkinterDnD
    HAS_DND = True
except ImportError:
    HAS_DND = False

OFFICE_EXTS = {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".odt", ".ods", ".odp", ".rtf"}
FILE_TYPES = [
    ("All supported", "*.pdf *.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff *.webp *.txt *.svg "
                      "*.epub *.xps *.doc *.docx *.xls *.xlsx *.ppt *.pptx *.odt *.rtf"),
    ("PDF", "*.pdf"),
    ("Images", "*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff *.webp"),
    ("All files", "*.*"),
]
IS_WIN = sys.platform == "win32"
IS_MAC = sys.platform == "darwin"

# --------------------------------------------------------------------------
# Themes & settings
# --------------------------------------------------------------------------
THEMES = {
    "light": dict(bg="#ececec", panel="#f7f7f7", fg="#1c1c1c", muted="#5f6368", border="#8d9299",
                  accent="#1a73e8", accent_fg="#ffffff", tab_bg="#d9d9d9", tab_sel="#ffffff",
                  canvas="#808080", btn="#e2e2e2", btn_hover="#d0d0d0", field="#ffffff",
                  danger="#d93025"),
    "dark": dict(bg="#1b1c1f", panel="#26282c", fg="#e8eaed", muted="#9aa0a6", border="#6b7078",
                 accent="#6ea8fe", accent_fg="#0b1a33", tab_bg="#2b2d31", tab_sel="#3f444d",
                 canvas="#0f1012", btn="#383b41", btn_hover="#4a4e56", field="#2b2d31",
                 danger="#f28b82"),
}
CONFIG_PATH = Path.home() / ".doc_printer.json"


def load_config() -> dict:
    try:
        return json.loads(CONFIG_PATH.read_text())
    except Exception:
        return {}


def save_config(cfg: dict):
    try:
        CONFIG_PATH.write_text(json.dumps(cfg))
    except Exception:
        pass


def set_dark_titlebar(win, dark: bool):
    """Windows 10/11 only: make the native title bar follow the theme."""
    if not IS_WIN:
        return
    try:
        import ctypes
        win.update()
        hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
        val = ctypes.c_int(1 if dark else 0)
        for attr in (20, 19):  # DWMWA_USE_IMMERSIVE_DARK_MODE (new / old value)
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    hwnd, attr, ctypes.byref(val), ctypes.sizeof(val)) == 0:
                break
    except Exception:
        pass


# --------------------------------------------------------------------------
# File conversion: everything becomes a PDF document in memory
# --------------------------------------------------------------------------
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}


def is_image(path) -> bool:
    return Path(str(path)).suffix.lower() in IMAGE_EXTS


URL_RE = re.compile(r"""(https?://[^\s"'<>]+|data:image/[^\s"'<>]+)""", re.I)
MAX_DOWNLOAD = 50 * 1024 * 1024


class DownloadCancelled(Exception):
    pass


class _V4HTTPSConnection(http.client.HTTPSConnection):
    """HTTPS connection that only tries IPv4 addresses. Some networks hang on IPv6 routes, which
    shows up as 'The handshake operation timed out' even though the browser works fine."""

    def connect(self):
        infos = socket.getaddrinfo(self.host, self.port, socket.AF_INET, socket.SOCK_STREAM)
        sock, last = None, None
        for fam, typ, proto, _, addr in infos:
            try:
                sock = socket.socket(fam, typ, proto)
                sock.settimeout(self.timeout)
                sock.connect(addr)
                break
            except OSError as e:
                last = e
                if sock:
                    sock.close()
                sock = None
        if sock is None:
            raise last or OSError("no IPv4 address found for this host")
        self.sock = self._context.wrap_socket(sock, server_hostname=self.host)


class _V4HTTPSHandler(urllib.request.HTTPSHandler):
    def https_open(self, req):
        return self.do_open(_V4HTTPSConnection, req, context=self._context)


def _download(url: str, timeout: float, ipv4: bool, on_progress, cancel):
    """Stream a URL into memory, reporting progress. `timeout` is how long the connection may
    stay silent - it is not a limit on the whole download, so big files are fine."""
    parts = urllib.parse.urlparse(url)
    req = urllib.request.Request(url, headers={
        "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/120 Safari/537.36",
        "Accept": "image/*,application/pdf;q=0.9,*/*;q=0.5",
        "Referer": f"{parts.scheme}://{parts.netloc}/",   # helps with hot-link protection
    })
    opener = (urllib.request.build_opener(_V4HTTPSHandler(context=ssl.create_default_context()))
              if ipv4 else urllib.request.build_opener())
    chunks, done, last_report = [], 0, 0.0
    with opener.open(req, timeout=timeout) as r:
        total = int(r.headers.get("Content-Length") or 0) or None
        ctype = r.headers.get_content_type()
        on_progress(0, total)
        while True:
            if cancel.is_set():
                raise DownloadCancelled()
            chunk = r.read(65536)
            if not chunk:
                break
            chunks.append(chunk)
            done += len(chunk)
            if done > MAX_DOWNLOAD:
                raise RuntimeError("file is larger than 50 MB")
            now = time.monotonic()
            if now - last_report >= 0.03:                 # about 30 updates a second
                last_report = now
                on_progress(done, total)
    on_progress(done, total or done)
    return b"".join(chunks), ctype


def fetch_url(url: str, on_progress=None, on_status=None, cancel=None):
    """Download a link. Returns (bytes, content_type). Handles http(s) and data: URIs.
    Failed connections are retried quickly: a normal try, one forced onto IPv4, then a
    patient last try - so a dead connection is given up on in under a minute."""
    if url.lower().startswith("data:"):
        header, _, payload = url.partition(",")
        if ";base64" in header:
            data = base64.b64decode(urllib.parse.unquote(payload))
        else:
            data = urllib.parse.unquote_to_bytes(payload)
        return data, header[5:].split(";")[0] or "image"

    cancel = cancel or threading.Event()
    on_progress = on_progress or (lambda d, t: None)
    on_status = on_status or (lambda s: None)
    attempts = ((10, False), (15, True), (30, False))
    last = None
    for n, (timeout, ipv4) in enumerate(attempts, 1):
        if cancel.is_set():
            raise DownloadCancelled()
        on_status("Connecting…" if n == 1 else f"Slow connection - retrying ({n}/{len(attempts)})…")
        try:
            return _download(url, timeout, ipv4, on_progress, cancel)
        except (DownloadCancelled, urllib.error.HTTPError, RuntimeError):
            raise                      # cancelled / 401 403 404 / too big: retrying will not help
        except (urllib.error.URLError, socket.timeout, TimeoutError, ssl.SSLError,
                ConnectionError, OSError) as e:
            last = e
    raise last


def explain_download_error(e: Exception) -> str:
    """Turn a network exception into a sentence a person can act on."""
    if isinstance(e, urllib.error.HTTPError):
        if e.code in (401, 403):
            return (f"the site refused the download (HTTP {e.code}) - "
                    "it probably needs you to be logged in")
        if e.code == 404:
            return "the image was not found (HTTP 404) - the link may have expired"
        return f"the server answered with an error (HTTP {e.code})"
    text = str(e).lower()
    if "timed out" in text or isinstance(e, (socket.timeout, TimeoutError)):
        return "the connection timed out - the site did not answer, even after 3 tries"
    if "certificate" in text:
        return "the site's security certificate was rejected"
    if "name or service not known" in text or "getaddrinfo" in text or "11001" in text:
        return "the address could not be found - check your internet connection"
    return str(e)


def looks_like_pdf(url: str) -> bool:
    return urllib.parse.urlparse(url).path.lower().endswith(".pdf")


def fmt_size(n: float) -> str:
    if n < 1024:
        return f"{int(n)} B"
    if n < 1024 ** 2:
        return f"{n / 1024:.0f} KB"
    return f"{n / 1024 ** 2:.1f} MB"


def _shorten(text: str, n: int) -> str:
    return text if len(text) <= n else text[:n - 1] + "…"


class DownloadJob:
    """One link being downloaded into one specific tab."""

    def __init__(self, url, name, tab):
        self.url, self.name, self.tab = url, name, tab
        self.cancel = threading.Event()
        self.finished = False
        self.row = None


def url_to_name(url: str, default_ext: str) -> str:
    if url.lower().startswith("data:"):
        return "pasted-image" + default_ext
    name = os.path.basename(urllib.parse.unquote(urllib.parse.urlparse(url).path)) or "web-image"
    return name if Path(name).suffix else name + default_ext


def file_uri(path) -> str:
    try:
        return Path(path).resolve().as_uri()
    except Exception:
        return str(path)


def image_pixel_size(path=None, data=None):
    """(width, height) in pixels of an image file or raw image bytes, or None."""
    try:
        from PIL import Image
        with Image.open(path if data is None else io.BytesIO(data)) as im:
            return im.size
    except Exception:
        return None


def image_title(name: str, size) -> str:
    """Browser-style image title:  photo.jpeg (2374×1396)"""
    return f"{name} ({size[0]}×{size[1]})" if size else name


def make_image_item(path=None, data=None, name=None, source=None) -> dict:
    """Everything the header/footer needs to know about one image page."""
    name = name or Path(path).name
    if source is None and path:
        source = file_uri(path)
    return dict(path=path, data=data, name=name, source=source or name,
                title=image_title(name, image_pixel_size(path, data)))


def _normalize_image_bytes(data: bytes):
    """Decode any image Pillow understands (incl. webp) -> (jpeg bytes, width, height)."""
    from PIL import Image, ImageOps
    im = Image.open(io.BytesIO(data))
    im.load()
    im = ImageOps.exif_transpose(im)         # honour the camera's rotation, like a browser does
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, "white")
        bg.paste(im, mask=im.split()[-1])
        im = bg
    else:
        im = im.convert("RGB")
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=95)
    return buf.getvalue(), im.width, im.height


def _image_stream(data: bytes):
    """-> (stream, width, height). Plain JPEG and PNG are embedded as they are - no slow
    decode and re-encode. Anything else (webp, rotated photos...) is converted first."""
    from PIL import Image
    with Image.open(io.BytesIO(data)) as im:
        w, h, fmt = im.width, im.height, im.format
        orient = im.getexif().get(0x0112, 1) if fmt == "JPEG" else 1
    if fmt in ("JPEG", "PNG") and orient in (None, 0, 1):
        return data, w, h
    return _normalize_image_bytes(data)


def image_to_pdf(path: str = None, page_size=None, margin=24, data: bytes = None) -> pymupdf.Document:
    """Place an image (file path OR raw bytes) on a page, scaled to fit."""
    if data is not None:
        try:
            stream, iw, ih = _image_stream(data)
        except Exception:
            raise RuntimeError("that link isn't an image or PDF I can read")
        src_kwargs = {"stream": stream}
    else:
        src = pymupdf.open(path)
        try:
            if src.page_count > 1:  # multi-frame tiff etc.
                return pymupdf.open("pdf", src.convert_to_pdf())
            iw, ih = src[0].rect.width, src[0].rect.height
        finally:
            src.close()
        src_kwargs = {"filename": path}

    w, h = page_size or pymupdf.paper_size("a4")
    if (iw > ih) != (w > h):  # match page orientation to the image
        w, h = h, w
    out = pymupdf.open()
    page = out.new_page(width=w, height=h)
    rect = pymupdf.Rect(margin, margin, w - margin, h - margin)
    try:
        page.insert_image(rect, keep_proportion=True, **src_kwargs)
    except Exception:
        if data is None:
            raise
        stream, iw, ih = _normalize_image_bytes(data)       # fall back to a clean re-encode
        page.insert_image(rect, keep_proportion=True, stream=stream)
    return out


def load_as_pdf(path: str) -> pymupdf.Document:
    ext = Path(path).suffix.lower()

    if ext == ".pdf":
        return pymupdf.open(path)

    if ext in IMAGE_EXTS:
        return image_to_pdf(path)

    if ext in OFFICE_EXTS:
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise RuntimeError(
                f"{ext} files need LibreOffice installed (the 'soffice' command)."
            )
        with tempfile.TemporaryDirectory() as tmp:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, path],
                check=True, capture_output=True, timeout=120,
            )
            out = Path(tmp) / (Path(path).stem + ".pdf")
            return pymupdf.open(stream=out.read_bytes(), filetype="pdf")

    src = pymupdf.open(path)
    try:
        return pymupdf.open("pdf", src.convert_to_pdf())
    finally:
        src.close()


# --------------------------------------------------------------------------
# Browser-style header & footer (date + title on top, address + page x/y at the bottom)
# --------------------------------------------------------------------------
HF_MARGIN = 36        # points kept free at the top and bottom for the header / footer
HF_SIDE = 28          # left / right text inset
HF_FONT, HF_SIZE = "helv", 8


def browser_date_stamp() -> str:
    n = datetime.now()
    return f"{n.day:02d}/{n.month:02d}/{n.year}, {n.hour:02d}:{n.minute:02d}"


def _text_w(text: str, size: float = HF_SIZE) -> float:
    return pymupdf.get_text_length(text, fontname=HF_FONT, fontsize=size)


def _fit(text: str, max_w: float, size: float = HF_SIZE) -> str:
    if _text_w(text, size) <= max_w:
        return text
    while text and _text_w(text + "...", size) > max_w:
        text = text[:-1]
    return text + "..."


def decorate_page(dst, src, pno, title, source, number, total, stamp):
    """Append a copy of src[pno] to dst: content scaled into the page body, with a browser-style
    header (date left, title centred) and footer (address left, page/total right)."""
    r = src[pno].rect
    W, H = r.width, r.height
    page = dst.new_page(width=W, height=H)
    page.show_pdf_page(pymupdf.Rect(0, HF_MARGIN, W, H - HF_MARGIN), src, pno)  # keeps proportions

    def put(x, y, text, size=HF_SIZE):
        page.insert_text((x, y), text, fontname=HF_FONT, fontsize=size, color=(0, 0, 0))

    # header
    top_y = 24
    put(HF_SIDE, top_y, stamp)
    start = HF_SIDE + _text_w(stamp) + 14
    avail = W - 2 * start
    if avail >= 60:
        t = _fit(title, avail)
        put((W - _text_w(t)) / 2, top_y, t)
    else:
        t = _fit(title, W - start - HF_SIDE)
        put(start, top_y, t)

    # footer
    bottom_y = H - 16
    num = f"{number}/{total}" if number is not None else ""
    if num:
        put(W - HF_SIDE - _text_w(num), bottom_y, num)
    room = W - 2 * HF_SIDE - (_text_w(num) + 16 if num else 0)
    size = HF_SIZE
    while size > 5.5 and _text_w(source, size) > room:   # keep the link whole: shrink first
        size -= 0.5
    put(HF_SIDE, bottom_y, _fit(source, room, size), size)


# --------------------------------------------------------------------------
# Printing helpers
# --------------------------------------------------------------------------
def list_printers():
    """Returns (names, default_name)."""
    names, default = [], ""
    try:
        if IS_WIN:
            import win32print
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            names = [p[2] for p in win32print.EnumPrinters(flags)]
            default = win32print.GetDefaultPrinter()
        else:
            out = subprocess.run(["lpstat", "-e"], capture_output=True, text=True).stdout
            names = [n.strip() for n in out.splitlines() if n.strip()]
            d = subprocess.run(["lpstat", "-d"], capture_output=True, text=True).stdout
            if ":" in d:
                default = d.split(":", 1)[1].strip()
    except Exception:
        pass
    return names, default


# --------------------------------------------------------------------------
# Printing back-ends
# PyMuPDF is NOT thread-safe, so every PyMuPDF call (building the job, rendering pages)
# happens on the MAIN thread. Background threads only run outside programs / printer APIs.
# --------------------------------------------------------------------------
PRINT_LOG = Path.home() / ".doc_printer_print.log"
# Windows job-status bits that mean "something is wrong with this job"
JOB_PROBLEMS = ((1, "the job or the queue is paused"),
                (2, "the printer reported an error"),
                (32, "the printer is offline"),
                (64, "the printer is out of paper"),
                (512, "the print queue is blocked"),
                (1024, "the printer needs attention (paper jam, cover open...)"))


class PrintCancelled(Exception):
    """The user pressed Cancel while pages were being sent."""


class PrintProblem(Exception):
    """Not a crash: the job was sent, but the printer or the queue reported a problem."""


def log_print(message: str):
    """Append a timestamped line to the print log so a failed job can be diagnosed later."""
    try:
        if PRINT_LOG.exists() and PRINT_LOG.stat().st_size > 200_000:        # keep it small
            PRINT_LOG.write_text(PRINT_LOG.read_text(encoding="utf-8")[-50_000:], encoding="utf-8")
        with open(PRINT_LOG, "a", encoding="utf-8") as f:
            f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S}  {message}\n")
    except Exception:
        pass


def find_sumatra():
    """Path of SumatraPDF if it is installed (the most dependable way to print PDFs), else None."""
    exe = shutil.which("SumatraPDF") or shutil.which("SumatraPDF.exe")
    if exe:
        return exe
    for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"),
                 os.environ.get("LOCALAPPDATA")):
        if base:
            candidate = Path(base) / "SumatraPDF" / "SumatraPDF.exe"
            if candidate.exists():
                return str(candidate)
    return None


def print_method_name() -> str:
    if IS_WIN:
        return "SumatraPDF" if find_sumatra() else "built-in Windows printing"
    return "CUPS (lp)"


def print_sumatra(exe: str, pdf_path: str, printer: str, duplex: str, copies: int):
    """Windows: let SumatraPDF send the PDF to the printer (vector quality, real duplex)."""
    settings = {"one": "simplex", "long": "duplexlong", "short": "duplexshort"}[duplex]
    settings += f",{copies}x,fit"
    cmd = [exe, "-print-to", printer, "-print-settings", settings, "-silent", "-exit-when-done", pdf_path]
    log_print("running: " + " ".join(f'"{c}"' if " " in c else c for c in cmd))
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=300,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if res.returncode != 0:
        raise RuntimeError((res.stderr or res.stdout or "").strip() or f"SumatraPDF failed (code {res.returncode})")


def print_gdi(pdf_path: str, printer: str, duplex: str, title: str, progress, label: str = ""):
    """Windows fallback: draws every page onto the printer through GDI. Runs on the MAIN thread.
    Safety rules: copies are sent as separate jobs (never by the driver), pages are rotated to
    fit the sheet, and any failure aborts the whole job so nothing is left half-spooled."""
    import win32con
    import win32gui
    import win32print
    import win32ui
    from PIL import Image, ImageWin

    doc = pymupdf.open(pdf_path)
    try:
        total = doc.page_count
        devmode = None
        hprinter = win32print.OpenPrinter(printer)
        try:
            props = win32print.GetPrinter(hprinter, 2)
            devmode = props.get("pDevMode")
            if devmode is not None:
                devmode.Copies = 1                   # never let the driver repeat pages
                devmode.Fields |= win32con.DM_COPIES
                try:                                 # only ask for duplex if the driver has it (DC_DUPLEX = 7)
                    can_duplex = win32print.DeviceCapabilities(printer, props.get("pPortName", ""), 7) == 1
                except Exception:
                    can_duplex = False
                if can_duplex:
                    devmode.Duplex = {"one": 1, "long": 2, "short": 3}[duplex]
                    devmode.Fields |= win32con.DM_DUPLEX
                elif duplex != "one":
                    log_print("the printer does not report duplex support - printing single-sided")
        finally:
            win32print.ClosePrinter(hprinter)

        dc = win32ui.CreateDCFromHandle(win32gui.CreateDC("WINSPOOL", printer, devmode))
        started = False
        try:
            area_w, area_h = dc.GetDeviceCaps(8), dc.GetDeviceCaps(10)       # HORZRES / VERTRES
            dpi_x, dpi_y = dc.GetDeviceCaps(88), dc.GetDeviceCaps(90)         # LOGPIXELSX / Y
            dc.StartDoc(title)
            started = True
            for n, page in enumerate(doc, 1):
                if progress.cancelled:
                    raise PrintCancelled()
                progress.set(f"{label}Sending page {n} of {total}…", n - 1, total)
                try:
                    dc.StartPage()
                    pw_pt, ph_pt = page.rect.width, page.rect.height
                    rotate = (pw_pt > ph_pt) != (area_w > area_h)   # turn the page to match the sheet
                    s_ = min(200, dpi_x) / 72                       # 200 dpi is plenty and keeps jobs small
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(s_, s_), alpha=False)
                    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                    if rotate:
                        img = img.rotate(90, expand=True)
                        pw, ph = ph_pt / 72 * dpi_x, pw_pt / 72 * dpi_y
                    else:
                        pw, ph = pw_pt / 72 * dpi_x, ph_pt / 72 * dpi_y
                    r = min(1.0, area_w / pw, area_h / ph)          # shrink only if it does not fit
                    w, h = int(pw * r), int(ph * r)
                    x, y = (area_w - w) // 2, (area_h - h) // 2
                    ImageWin.Dib(img).draw(dc.GetHandleOutput(), (x, y, x + w, y + h))
                    dc.EndPage()
                except Exception as e:
                    raise RuntimeError(f"page {n} could not be sent: {e}") from e
            dc.EndDoc()
            started = False
        except BaseException:
            if started:                              # never leave a half-finished job in the queue
                try:
                    dc.AbortDoc()
                except Exception:
                    pass
            raise
        finally:
            dc.DeleteDC()
    finally:
        doc.close()


def windows_queue_check(printer: str, names, seconds: int = 20) -> str:
    """Watch the Windows print queue for a few seconds. Raises PrintProblem if the job gets
    stuck ('Unknown status'), or the printer is offline / out of paper / in error."""
    import win32print
    hp = win32print.OpenPrinter(printer)
    try:
        end = time.monotonic() + seconds
        seen, jobs = False, []
        while time.monotonic() < end:
            jobs = [j for j in win32print.EnumJobs(hp, 0, 200, 1)
                    if any(n in (j.get("pDocument") or "") for n in names)]
            if jobs:
                seen = True
                for j in jobs:
                    bad = [text for bit, text in JOB_PROBLEMS if j.get("Status", 0) & bit]
                    if bad:
                        raise PrintProblem("The job was sent, but Windows reports: " + "; ".join(bad) + ".")
            elif seen:
                return "The print queue is empty again, so the job has been handed to the printer."
            time.sleep(1)
        if seen:
            if any(j.get("Status", 0) == 0 for j in jobs):
                raise PrintProblem(
                    "The job is stuck in the print queue with 'Unknown status'.\n"
                    "Check that the printer is switched on and connected, then open "
                    "Settings > Printers & scanners > your printer > Open print queue, "
                    "cancel the stuck job and print again.")
            return "The job is in the printer queue and still printing."
        return ""
    finally:
        win32print.ClosePrinter(hp)


def print_cups(pdf_path: str, printer: str, duplex: str, copies: int, title: str) -> str:
    """macOS / Linux: send the PDF through the CUPS 'lp' command."""
    sides = {"one": "one-sided", "long": "two-sided-long-edge", "short": "two-sided-short-edge"}[duplex]
    cmd = ["lp", "-t", title, "-n", str(copies), "-o", f"sides={sides}", "-o", "fit-to-page"]
    if printer:
        cmd += ["-d", printer]
    cmd.append(pdf_path)
    log_print("running: " + " ".join(cmd))
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    if res.returncode != 0:
        raise RuntimeError(res.stderr.strip() or "lp failed")
    return res.stdout.strip()


# --------------------------------------------------------------------------
# Tab bar: bordered tabs that show the FULL file name and wrap onto extra rows
# --------------------------------------------------------------------------
class TabBar(tk.Frame):
    GAP = 4

    def __init__(self, master, app):
        super().__init__(master, bd=0, highlightthickness=0, height=1)
        self.app = app
        self.chips = []
        self._last_width = 0
        self.bind("<Configure>", self._on_configure)

    def add(self, tab, text):
        outer = tk.Frame(self, bd=0, cursor="hand2")        # outer frame = the visible border
        inner = tk.Frame(outer, bd=0)
        inner.pack(padx=2, pady=2)
        name = tk.Label(inner, text=text, anchor="w", justify="left", padx=10, pady=6)
        close = tk.Label(inner, text="✕", padx=8, pady=6, cursor="hand2")
        name.pack(side="left")
        close.pack(side="left")
        chip = dict(tab=tab, outer=outer, inner=inner, name=name, close=close)

        for w in (outer, inner, name):
            w.bind("<Button-1>", lambda e, t=tab: self.app.select_tab(t))
            w.bind("<ButtonRelease-2>", lambda e, t=tab: self.app.close_tab(t))
        close.bind("<Button-1>", lambda e, t=tab: self.app.close_tab(t))
        close.bind("<Enter>", lambda e, c=chip: c["close"].configure(fg=self.app.t["danger"]))
        close.bind("<Leave>", lambda e, c=chip: self._paint(c))

        self.chips.append(chip)
        self.restyle()
        self.reflow()

    def set_label(self, tab, text):
        for c in self.chips:
            if c["tab"] is tab:
                c["name"].configure(text=text)
        self.reflow()

    def remove(self, tab):
        for c in list(self.chips):
            if c["tab"] is tab:
                self.chips.remove(c)
                c["outer"].destroy()
        self.reflow()

    def _paint(self, c):
        t = self.app.t
        sel = c["tab"] is self.app.current()
        c["outer"].configure(bg=t["accent"] if sel else t["border"])
        bg = t["tab_sel"] if sel else t["tab_bg"]
        c["inner"].configure(bg=bg)
        c["name"].configure(bg=bg, fg=t["fg"] if sel else t["muted"])
        c["close"].configure(bg=bg, fg=t["muted"])

    def restyle(self):
        self.configure(bg=self.app.t["bg"])
        for c in self.chips:
            self._paint(c)

    def _on_configure(self, event):
        if event.width != self._last_width:
            self._last_width = event.width
            self.reflow()

    def reflow(self):
        width = self.winfo_width()
        if width <= 1:
            width = 900
        wrap = max(160, width - 90)               # only very long names get wrapped
        for c in self.chips:
            c["name"].configure(wraplength=wrap)
        self.update_idletasks()
        x = y = rowh = 0
        for c in self.chips:
            w, h = c["outer"].winfo_reqwidth(), c["outer"].winfo_reqheight()
            if x and x + w > width:
                x, y, rowh = 0, y + rowh + self.GAP, 0
            c["outer"].place(x=x, y=y)
            x += w + self.GAP
            rowh = max(rowh, h)
        self.configure(height=(y + rowh) if self.chips else 1)


# --------------------------------------------------------------------------
# A progress row shown inside the tab a link was dropped on
# --------------------------------------------------------------------------
class DownloadRow(ttk.Frame):
    """Progress row. Grid layout: only the message column shrinks when the tab is narrow, so
    the Retry / Cancel buttons on the right always stay visible."""

    def __init__(self, master, app, job):
        super().__init__(master, style="Panel.TFrame", padding=(10, 5))
        self.app, self.job = app, job
        self.t0 = time.monotonic()
        self.columnconfigure(3, weight=1)
        ttk.Label(self, text="⬇", style="Panel.TLabel").grid(row=0, column=0)
        ttk.Label(self, text=_shorten(job.name, 30), style="Panel.TLabel", width=30).grid(
            row=0, column=1, padx=(6, 10))
        self.bar = ttk.Progressbar(self, mode="indeterminate", length=200,
                                   style="Fine.Horizontal.TProgressbar")
        self.bar.grid(row=0, column=2)
        self.msg = ttk.Label(self, text="Waiting…", style="Panel.TLabel", anchor="w")
        self.msg.grid(row=0, column=3, sticky="ew", padx=10)
        self.retry = ttk.Button(self, text="↻  Retry", width=9, style="Accent.TButton",
                                command=lambda: app.retry_download(job))
        self.retry.grid(row=0, column=4, padx=(0, 6))
        self.retry.grid_remove()                      # only shown after a failure
        self.btn = ttk.Button(self, text="Cancel", width=9, command=lambda: app.cancel_download(job))
        self.btn.grid(row=0, column=5)
        self.bar.start(12)

    def set_status(self, text):
        self.msg.configure(text=text)

    def set_progress(self, done, total):
        if total:
            if str(self.bar.cget("mode")) != "determinate":
                self.bar.stop()
                self.bar.configure(mode="determinate")
            self.bar.configure(maximum=total)
            self.bar["value"] = done
            dt = time.monotonic() - self.t0
            speed = f"   ({fmt_size(done / dt)}/s)" if dt > 0.5 and done else ""
            self.msg.configure(text=f"{done * 100 / total:.1f}%   "
                                    f"{fmt_size(done)} of {fmt_size(total)}{speed}")
        else:
            self.msg.configure(text=f"{fmt_size(done)} downloaded")

    def set_failed(self, text):
        self.bar.stop()
        self.bar.configure(mode="determinate", maximum=100)
        self.bar["value"] = 0
        self.msg.configure(text="✗  " + text)
        self.btn.configure(text="Dismiss")
        self.retry.grid()                             # show the Retry button

    def reset(self):
        self.t0 = time.monotonic()
        self.retry.grid_remove()
        self.btn.configure(text="Cancel")
        self.bar.configure(mode="indeterminate")
        self.bar.start(12)
        self.msg.configure(text="Waiting…")


# --------------------------------------------------------------------------
# One tab = one document: page-thumbnail sidebar + scrollable lazy preview
# --------------------------------------------------------------------------
class DocTab(ttk.Frame):
    PAD = 14
    SIDE_W = 176
    THUMB_CANVAS_W = 150
    THUMB_W = 112

    def __init__(self, master, app, path, doc, source=None, title=None, is_image=False):
        super().__init__(master)
        self.app, self.path, self.doc = app, path, doc
        self.name = Path(path).name
        if source is None:                       # what a browser would show as the address
            source = file_uri(path) if os.path.exists(path) else str(path)
        self.source = source
        self.title = title or self.name          # header title (images: name + pixel size)
        self.meta = [None] * len(doc)            # per-page overrides, e.g. images added later
        self.kinds = [bool(is_image)] * len(doc) # True for pages that are pictures
        t = app.t

        # main preview state
        self.images = {}       # page -> (PhotoImage, canvas item id)
        self.tops, self.sizes = [], []
        self._view_w = 1
        self._total_h = 1
        self._last_width = 0
        self._forced = None    # (page, scroll y) right after clicking a thumbnail
        self.cur = 0

        # thumbnail state
        self.th_images = {}
        self.th_tops, self.th_dims, self.th_scales, self.th_x, self.th_labels = [], [], [], [], []
        self.th_sel = None

        # ---- sidebar (page list) ----
        self.side = ttk.Frame(self, style="Panel.TFrame", width=self.SIDE_W)
        self.side.pack_propagate(False)
        self.side_title = ttk.Label(self.side, style="Panel.TLabel", padding=(10, 8))
        self.side_title.pack(side="top", fill="x")
        self.tvbar = ttk.Scrollbar(self.side, orient="vertical")
        self.tcanvas = tk.Canvas(self.side, width=self.THUMB_CANVAS_W, highlightthickness=0,
                                 bd=0, bg=t["panel"], cursor="hand2")
        self.tvbar.configure(command=self.tcanvas.yview)
        self.tcanvas.configure(yscrollcommand=self._th_yscroll)
        self.tvbar.pack(side="right", fill="y")
        self.tcanvas.pack(side="left", fill="both", expand=True)
        self.tcanvas.bind("<Configure>", lambda e: self.th_render_visible())
        self.tcanvas.bind("<Button-1>", self._th_click)
        self.sep = ttk.Separator(self, orient="vertical")

        # ---- main preview ----
        self.main = ttk.Frame(self)
        self.canvas = tk.Canvas(self.main, bg=t["canvas"], highlightthickness=0, bd=0)
        self.vbar = ttk.Scrollbar(self.main, orient="vertical", command=self.canvas.yview)
        self.hbar = ttk.Scrollbar(self.main, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=self._yscroll, xscrollcommand=self.hbar.set)
        self.status = ttk.Label(self.main, anchor="w", style="Panel.TLabel", padding=(10, 4))

        self.status.pack(side="bottom", fill="x")
        self.hbar.pack(side="bottom", fill="x")
        self.vbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.canvas.bind("<Configure>", self._on_configure)

        # download tray: progress bars for links dropped on THIS tab
        self.tray = ttk.Frame(self.main, style="Panel.TFrame")
        self.rows = {}
        self._tray_shown = False

        # right-click menu on a page: delete just that page (with undo)
        self._undo = []
        seqs = ("<Button-3>",) + (("<Button-2>", "<Control-Button-1>") if IS_MAC else ())
        for seq in seqs:
            self.canvas.bind(seq, self._on_page_menu)
            self.tcanvas.bind(seq, self._on_thumb_menu)

        self.main.pack(side="left", fill="both", expand=True)
        self.set_side_visible(app.show_thumbs.get())
        self.refresh_thumbs()

    # ---------------- sidebar visibility / theme ----------------
    def set_side_visible(self, visible):
        if visible:
            self.side.pack(side="left", fill="y", before=self.main)
            self.sep.pack(side="left", fill="y", before=self.main)
        else:
            self.side.pack_forget()
            self.sep.pack_forget()

    def apply_theme(self):
        t = self.app.t
        self.canvas.configure(bg=t["canvas"])
        self.refresh_thumbs()

    # ---------------- main preview ----------------
    def _scale(self):
        return self.app.zoom * 96 / 72

    def page_meta(self, i):
        """(title, address) shown in the header/footer of page i."""
        m = self.meta[i] if i < len(self.meta) else None
        return (m["title"], m["source"]) if m else (self.title, self.source)

    def _is_picture(self, i):
        return i < len(self.kinds) and self.kinds[i]

    def needs_decor(self, i):
        """Header & footer are only drawn on picture pages - PDF pages are left untouched."""
        return bool(self.app.hf.get() and self._is_picture(i))

    def any_decor(self):
        return any(self.needs_decor(i) for i in range(len(self.doc)))

    def decor_args(self, i):
        """Header/footer content for page i: title, address and 'page/total' within this tab."""
        title, source = self.page_meta(i)
        return dict(title=title, source=source, number=i + 1, total=len(self.doc))

    def page_pixmap(self, i, scale):
        """Render page i, with the header & footer drawn in when it is a picture page."""
        matrix = pymupdf.Matrix(scale, scale)
        if self.needs_decor(i):
            tmp = pymupdf.open()
            try:
                decorate_page(tmp, self.doc, i, stamp=browser_date_stamp(), **self.decor_args(i))
                return tmp[0].get_pixmap(matrix=matrix, alpha=False)
            finally:
                tmp.close()
        return self.doc[i].get_pixmap(matrix=matrix, alpha=False)

    def decorated_copy(self):
        """A copy of this document with the header & footer on its picture pages (for printing)."""
        out = pymupdf.open()
        stamp = browser_date_stamp()
        for i in range(len(self.doc)):
            if self.needs_decor(i):
                decorate_page(out, self.doc, i, stamp=stamp, **self.decor_args(i))
            else:
                out.insert_pdf(self.doc, from_page=i, to_page=i)
        return out

    def relayout(self):
        self.canvas.delete("all")
        self.images.clear()
        s = self._scale()
        self.sizes = [(int(p.rect.width * s), int(p.rect.height * s)) for p in self.doc]
        total_w = max([w for w, _ in self.sizes] + [1]) + 2 * self.PAD
        self._view_w = max(self.canvas.winfo_width(), total_w)

        y = self.PAD
        self.tops = []
        for i, (w, h) in enumerate(self.sizes):
            x = (self._view_w - w) // 2
            self.tops.append(y)
            self.canvas.create_rectangle(x, y, x + w, y + h, fill="white", outline="#222")
            y += h + self.PAD
        self._total_h = max(y, 1)
        self.canvas.configure(scrollregion=(0, 0, self._view_w, self._total_h))
        self._forced = None
        self.render_visible()

    def _current_page(self):
        y = self.canvas.canvasy(0)
        if self._forced and abs(y - self._forced[1]) < 2:
            return self._forced[0]
        self._forced = None
        mid = y + self.canvas.winfo_height() / 2
        return max([i for i, t in enumerate(self.tops) if t <= mid] + [0])

    def render_visible(self):
        if not self.tops:
            return
        top = self.canvas.canvasy(0)
        bottom = top + self.canvas.winfo_height()
        visible = {i for i, (t, (_, h)) in enumerate(zip(self.tops, self.sizes))
                   if t + h >= top - 200 and t <= bottom + 200}

        s = self._scale()
        for i in visible:
            if i in self.images:
                continue
            pix = self.page_pixmap(i, s)
            img = tk.PhotoImage(data=pix.tobytes("ppm"))
            w, _ = self.sizes[i]
            item = self.canvas.create_image((self._view_w - w) // 2, self.tops[i],
                                            anchor="nw", image=img)
            self.images[i] = (img, item)

        if len(self.images) > 14:                      # free memory far from the viewport
            for i in [k for k in self.images if k not in visible]:
                self.canvas.delete(self.images[i][1])
                del self.images[i]

        cur = self._current_page()
        if cur != self.cur or not self.status.cget("text"):
            self.cur = cur
            self.th_highlight(cur)
        self.status.config(text=f"{self.name}     Page {cur + 1} of {len(self.doc)}")

    def _yscroll(self, a, b):
        self.vbar.set(a, b)
        self.render_visible()

    def _on_configure(self, event):
        if event.width != self._last_width:
            self._last_width = event.width
            self.relayout()
        else:
            self.render_visible()

    def scroll(self, units):
        self.canvas.yview_scroll(units, "units")

    def goto_page(self, i):
        if not (0 <= i < len(self.tops)):
            return
        self.canvas.yview_moveto(max(0.0, (self.tops[i] - self.PAD) / self._total_h))
        self.update_idletasks()
        self._forced = (i, self.canvas.canvasy(0))
        self.render_visible()

    def append_images(self, items):
        """Add images (dicts from make_image_item) to the end of this document, one page each.
        Each image keeps its own title and address for the header/footer."""
        first_new = len(self.doc)
        for it in items:
            last = self.doc[-1].rect if len(self.doc) else None
            size = (last.width, last.height) if last else None
            part = (image_to_pdf(data=it["data"], page_size=size) if it.get("data") is not None
                    else image_to_pdf(str(it["path"]), page_size=size))
            self.meta += [dict(title=it["title"], source=it["source"])] * part.page_count
            self.kinds += [True] * part.page_count
            self.doc.insert_pdf(part)
            part.close()
        self.app.refresh_previews()          # also re-numbers the tabs that come after this one
        self.update_idletasks()
        if first_new < len(self.tops):
            self.goto_page(first_new)

    def fill_from_pdf(self, pdf, source, title):
        """Fill an empty placeholder tab with a downloaded PDF."""
        n = pdf.page_count
        self.doc.insert_pdf(pdf)
        self.meta += [None] * n
        self.kinds += [False] * n
        self.source, self.title = source, title
        pdf.close()
        self.app.refresh_previews()

    # ---------------- download tray ----------------
    def add_download_row(self, job):
        row = DownloadRow(self.tray, self.app, job)
        row.pack(fill="x")
        self.rows[job] = row
        job.row = row
        if not self._tray_shown:
            self.tray.pack(side="bottom", fill="x", before=self.canvas)
            self._tray_shown = True

    def remove_download_row(self, job):
        row = self.rows.pop(job, None)
        if row is not None:
            row.destroy()
        job.row = None
        if not self.rows and self._tray_shown:
            self.tray.pack_forget()
            self._tray_shown = False

    # ---------------- right-click: delete one page ----------------
    def _page_at_canvas(self, event):
        x, y = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        for i, (t, (w, h)) in enumerate(zip(self.tops, self.sizes)):
            x0 = (self._view_w - w) // 2
            if t <= y <= t + h and x0 <= x <= x0 + w:
                return i
        return None

    def _page_at_thumb(self, event):
        y = self.tcanvas.canvasy(event.y)
        for i, (ty, (_, h)) in enumerate(zip(self.th_tops, self.th_dims)):
            if ty - 8 <= y <= ty + h + 26:
                return i
        return None

    def _on_page_menu(self, event):
        self._popup_page_menu(self._page_at_canvas(event), event)

    def _on_thumb_menu(self, event):
        self._popup_page_menu(self._page_at_thumb(event), event)

    def _popup_page_menu(self, i, event):
        if i is None:
            return
        self.cur = i
        self.th_highlight(i, scroll=False)
        t = self.app.t
        menu = tk.Menu(self, tearoff=0, bg=t["panel"], fg=t["fg"], activebackground=t["accent"],
                       activeforeground=t["accent_fg"], disabledforeground=t["muted"], bd=1)
        menu.add_command(label=f"Page {i + 1} of {len(self.doc)}", state="disabled")
        menu.add_separator()
        menu.add_command(label=f"Delete page {i + 1}", command=lambda: self.delete_page(i))
        menu.add_command(label="Undo delete", state="normal" if self._undo else "disabled",
                         command=self.undo_delete)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def delete_page(self, i):
        if not (0 <= i < len(self.doc)):
            return
        keep = pymupdf.open()                        # a copy of the page so it can be restored
        keep.insert_pdf(self.doc, from_page=i, to_page=i)
        self._undo.append((i, keep, self.meta[i] if i < len(self.meta) else None,
                           self.kinds[i] if i < len(self.kinds) else False))
        if len(self._undo) > 30:
            self._undo.pop(0)[1].close()
        self.doc.delete_page(i)
        if i < len(self.meta):
            del self.meta[i]
        if i < len(self.kinds):
            del self.kinds[i]
        self._after_page_change(i)

    def undo_delete(self):
        if not self._undo:
            return
        i, keep, meta, kind = self._undo.pop()
        i = min(i, len(self.doc))
        self.doc.insert_pdf(keep, start_at=i if i < len(self.doc) else -1)
        keep.close()
        self.meta.insert(i, meta)
        self.kinds.insert(i, kind)
        self._after_page_change(i)

    def _after_page_change(self, i):
        self.cur = max(0, min(i, len(self.doc) - 1))
        self.app.refresh_previews()                  # also re-numbers the tabs after this one
        self.update_idletasks()
        if len(self.doc):
            self.goto_page(self.cur)
        else:
            self.status.config(text=f"{self.name}     (no pages)")

    # ---------------- page thumbnails ----------------
    def refresh_thumbs(self):
        t = self.app.t
        c = self.tcanvas
        c.configure(bg=t["panel"])
        c.delete("all")
        self.th_images.clear()
        self.th_tops, self.th_dims, self.th_scales, self.th_x, self.th_labels = [], [], [], [], []
        cw = self.THUMB_CANVAS_W
        y = 12
        for i, p in enumerate(self.doc):
            pw, ph = p.rect.width, p.rect.height
            sc = min(self.THUMB_W / pw, self.THUMB_W * 1.8 / ph)
            w, h = max(1, int(pw * sc)), max(1, int(ph * sc))
            x = (cw - w) // 2
            c.create_rectangle(x, y, x + w, y + h, fill="white", outline=t["border"])
            self.th_labels.append(c.create_text(cw // 2, y + h + 12, text=str(i + 1), fill=t["muted"]))
            self.th_tops.append(y)
            self.th_dims.append((w, h))
            self.th_scales.append(sc)
            self.th_x.append(x)
            y += h + 32
        c.configure(scrollregion=(0, 0, cw, y))
        self._th_total = max(y, 1)
        self.th_sel = c.create_rectangle(0, 0, 0, 0, outline=t["accent"], width=3, tags="sel")
        self.side_title.configure(text=f"Pages  ({len(self.doc)})")
        self.th_highlight(min(self.cur, max(0, len(self.doc) - 1)), scroll=False)
        self.th_render_visible()

    def th_highlight(self, i, scroll=True):
        if not self.th_tops or self.th_sel is None:
            return
        t = self.app.t
        c = self.tcanvas
        i = max(0, min(i, len(self.th_tops) - 1))
        x, y = self.th_x[i], self.th_tops[i]
        w, h = self.th_dims[i]
        c.coords(self.th_sel, x - 3, y - 3, x + w + 3, y + h + 3)
        c.tag_raise("sel")
        for j, lab in enumerate(self.th_labels):
            c.itemconfigure(lab, fill=t["fg"] if j == i else t["muted"])
        if scroll:
            top = c.canvasy(0)
            bottom = top + c.winfo_height()
            if y - 12 < top or y + h + 30 > bottom:
                c.yview_moveto(max(0.0, (y - 20) / self._th_total))

    def th_render_visible(self):
        if not self.th_tops:
            return
        c = self.tcanvas
        top = c.canvasy(0)
        bottom = top + c.winfo_height()
        visible = {i for i, (y, (_, h)) in enumerate(zip(self.th_tops, self.th_dims))
                   if y + h >= top - 150 and y <= bottom + 150}
        for i in visible:
            if i in self.th_images:
                continue
            sc = self.th_scales[i]
            pix = self.page_pixmap(i, sc)
            img = tk.PhotoImage(data=pix.tobytes("ppm"))
            item = c.create_image(self.th_x[i], self.th_tops[i], anchor="nw", image=img)
            self.th_images[i] = (img, item)
        if len(self.th_images) > 80:
            for i in [k for k in self.th_images if k not in visible]:
                c.delete(self.th_images[i][1])
                del self.th_images[i]
        c.tag_raise("sel")

    def _th_yscroll(self, a, b):
        self.tvbar.set(a, b)
        self.th_render_visible()

    def _th_click(self, event):
        y = self.tcanvas.canvasy(event.y)
        for i, (ty, (_, h)) in enumerate(zip(self.th_tops, self.th_dims)):
            if ty - 8 <= y <= ty + h + 26:
                self.cur = i
                self.th_highlight(i, scroll=False)
                self.goto_page(i)
                break


# --------------------------------------------------------------------------
# Dialogs
# --------------------------------------------------------------------------
class PrintProgress(tk.Toplevel):
    """Modal 'sending to the printer' window with a progress bar and a Cancel button."""

    def __init__(self, app):
        super().__init__(app.root)
        self.cancelled = False
        self.configure(bg=app.t["bg"])
        self.title("Printing")
        self.resizable(False, False)
        self.transient(app.root)
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        f = ttk.Frame(self, padding=18)
        f.pack()
        self.label = ttk.Label(f, text="Preparing…", width=52)
        self.label.pack(anchor="w")
        self.bar = ttk.Progressbar(f, length=380, mode="determinate",
                                   style="Fine.Horizontal.TProgressbar")
        self.bar.pack(pady=(10, 12))
        ttk.Button(f, text="Cancel", command=self.cancel).pack(anchor="e")
        self.update_idletasks()
        x = app.root.winfo_rootx() + (app.root.winfo_width() - self.winfo_reqwidth()) // 2
        y = app.root.winfo_rooty() + (app.root.winfo_height() - self.winfo_reqheight()) // 2
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        try:
            self.grab_set()
        except tk.TclError:
            pass

    def cancel(self):
        self.cancelled = True
        self.label.configure(text="Cancelling…")

    def set(self, text, value=0, maximum=1):
        self.label.configure(text=text)
        self.bar.configure(maximum=maximum)
        self.bar["value"] = value
        self.update()                       # keeps the window alive and lets Cancel work


class PrintDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.configure(bg=app.t["bg"])
        self.title("Print")
        self.resizable(False, False)
        self.transient(app.root)
        self.grab_set()

        names, default = list_printers()
        self.printer = tk.StringVar(value=default or (names[0] if names else ""))
        self.scope = tk.StringVar(value="all" if len(app.tabs()) > 1 else "current")
        self.duplex = tk.StringVar(value="long")
        self.copies = tk.IntVar(value=1)
        self.pad = tk.BooleanVar(value=True)

        f = ttk.Frame(self, padding=14)
        f.pack(fill="both", expand=True)

        ttk.Label(f, text="Printer").grid(row=0, column=0, sticky="w")
        ttk.Combobox(f, textvariable=self.printer, values=names, width=36).grid(
            row=0, column=1, sticky="ew", pady=3)

        ttk.Label(f, text="Print").grid(row=1, column=0, sticky="nw", pady=(8, 0))
        box = ttk.Frame(f)
        box.grid(row=1, column=1, sticky="w", pady=(8, 0))
        ttk.Radiobutton(box, text="Current tab only", variable=self.scope, value="current").pack(anchor="w")
        ttk.Radiobutton(box, text=f"All {len(app.tabs())} tabs as one document",
                        variable=self.scope, value="all").pack(anchor="w")

        ttk.Label(f, text="Sides").grid(row=2, column=0, sticky="nw", pady=(8, 0))
        box = ttk.Frame(f)
        box.grid(row=2, column=1, sticky="w", pady=(8, 0))
        ttk.Radiobutton(box, text="Double-sided (flip on long edge)", variable=self.duplex, value="long").pack(anchor="w")
        ttk.Radiobutton(box, text="Double-sided (flip on short edge)", variable=self.duplex, value="short").pack(anchor="w")
        ttk.Radiobutton(box, text="Single-sided", variable=self.duplex, value="one").pack(anchor="w")

        ttk.Checkbutton(f, text="Start each document on a new sheet (adds a blank back page if needed)",
                        variable=self.pad).grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))

        ttk.Checkbutton(f, text="Header & footer on pictures only (date, title, address, page number)",
                        variable=app.hf, command=app.toggle_hf).grid(
            row=4, column=0, columnspan=2, sticky="w", pady=(8, 0))

        ttk.Label(f, text="Copies").grid(row=5, column=0, sticky="w", pady=(8, 0))
        ttk.Spinbox(f, from_=1, to=99, textvariable=self.copies, width=5).grid(
            row=5, column=1, sticky="w", pady=(8, 0))

        # exactly what is about to be printed - check it before pressing Print
        self.summary = ttk.Label(f, justify="left", style="Panel.TLabel", padding=10)
        self.summary.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        for var in (self.scope, self.duplex, self.pad):
            var.trace_add("write", lambda *_: self.refresh_summary())
        self.refresh_summary()

        btns = ttk.Frame(f)
        btns.grid(row=7, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(btns, text="Save as PDF…", command=lambda: self.go(to_pdf=True)).pack(side="left")
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Print", command=self.go).pack(side="right")

    def refresh_summary(self):
        self.summary.configure(text=self.app.job_summary(self.scope.get(), self.pad.get(),
                                                         self.duplex.get()))

    def go(self, to_pdf=False):
        try:
            copies = max(1, int(self.copies.get()))
        except tk.TclError:
            copies = 1
        args = (self.printer.get(), self.scope.get(), self.duplex.get(), copies, self.pad.get())
        self.destroy()  # close first so a file dialog can open cleanly
        self.app.print_job(*args, to_pdf=to_pdf)


# --------------------------------------------------------------------------
# Main application
# --------------------------------------------------------------------------
class App:
    def __init__(self):
        self.cfg = load_config()
        self.root = TkinterDnD.Tk() if HAS_DND else tk.Tk()
        self.root.title("Doc Printer")
        self.root.geometry("1180x800")
        self.root.minsize(1090, 440)
        self.style = ttk.Style(self.root)
        self.style.theme_use("clam")

        self.dark = tk.BooleanVar(value=self.cfg.get("theme", "dark") == "dark")
        self.show_thumbs = tk.BooleanVar(value=self.cfg.get("thumbs", True))
        self.hf = tk.BooleanVar(value=self.cfg.get("header_footer", True))
        self._printing = False                       # True while a print job is being sent
        self._print_result = None                    # set by the print thread, read by the window
        self._print_dir = None                       # temporary folder holding the job's PDF
        self._print_pages = 0
        self._print_printer = ""
        self._last_drop = ("", 0.0)                  # guards against one drop being handled twice
        self._jobs = []                              # running / failed downloads
        self._events = queue.Queue()                 # worker threads -> UI thread
        self._slots = threading.Semaphore(4)         # at most 4 downloads at once
        self._polling = False
        self.t = THEMES["dark" if self.dark.get() else "light"]
        self.zoom = 1.0
        self._tabs = []
        self._current = None

        # ---- toolbar ----
        # The Print button is packed first (on the right) so it keeps its space when the
        # window gets narrow; the left-hand items are the ones that get clipped instead.
        bar = ttk.Frame(self.root, padding=(8, 8, 8, 4))
        bar.pack(side="top", fill="x")
        ttk.Button(bar, text="🖨  Print…", command=self.open_print).pack(side="right")
        ttk.Button(bar, text="Add files…", command=self.add_dialog).pack(side="left")
        ttk.Button(bar, text="Close tab", command=lambda: self.close_tab()).pack(side="left", padx=4)
        ttk.Button(bar, text="Close all tabs", command=self.close_all_tabs).pack(side="left")
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(bar, text="Zoom –", width=7, command=lambda: self.set_zoom(self.zoom / 1.2)).pack(side="left")
        self.zoom_lbl = ttk.Label(bar, text="100%", width=5, anchor="center")
        self.zoom_lbl.pack(side="left")
        ttk.Button(bar, text="Zoom +", width=7, command=lambda: self.set_zoom(self.zoom * 1.2)).pack(side="left")
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Checkbutton(bar, text="Page panel", variable=self.show_thumbs,
                        command=self.toggle_thumbs).pack(side="left")
        ttk.Checkbutton(bar, text="Header & footer", variable=self.hf,
                        command=self.toggle_hf).pack(side="left", padx=(10, 0))
        ttk.Checkbutton(bar, text="Dark mode", variable=self.dark,
                        command=self.toggle_theme).pack(side="left", padx=(10, 0))

        # ---- tabs (top) + content ----
        self.tabbar = TabBar(self.root, self)
        self.tabbar.pack(side="top", fill="x", padx=8, pady=(2, 6))
        self.content = ttk.Frame(self.root)
        self.content.pack(side="top", fill="both", expand=True)

        hint = "Drag & drop files anywhere in this window" if HAS_DND else \
               "Click 'Add files…' (install tkinterdnd2 to enable drag & drop)"
        self.hint = ttk.Label(self.content, text=hint, style="Hint.TLabel")
        self.hint.place(relx=0.5, rely=0.5, anchor="center")

        if HAS_DND:
            self.root.drop_target_register(DND_ALL)
            self.root.dnd_bind("<<Drop>>", self.on_drop)

        r = self.root
        r.bind_all("<MouseWheel>", self.on_wheel)
        r.bind_all("<Button-4>", lambda e: self.on_wheel(e, 1))
        r.bind_all("<Button-5>", lambda e: self.on_wheel(e, -1))
        r.bind_all("<Control-o>", lambda e: self.add_dialog())
        r.bind_all("<Control-w>", lambda e: self.close_tab())
        r.bind_all("<Control-z>", self._undo_shortcut)
        r.bind_all("<Control-Shift-W>", lambda e: self.close_all_tabs())
        r.bind_all("<Control-p>", lambda e: self.open_print())
        r.bind_all("<Control-plus>", lambda e: self.set_zoom(self.zoom * 1.2))
        r.bind_all("<Control-equal>", lambda e: self.set_zoom(self.zoom * 1.2))
        r.bind_all("<Control-minus>", lambda e: self.set_zoom(self.zoom / 1.2))
        r.bind_all("<Control-Tab>", lambda e: self.cycle_tab(1))
        for seq in ("<Control-Shift-Tab>", "<Control-ISO_Left_Tab>"):
            try:
                r.bind_all(seq, lambda e: self.cycle_tab(-1))
            except tk.TclError:
                pass

        self.apply_theme()

    # ---------------- theme ----------------
    def apply_theme(self):
        t = self.t = THEMES["dark" if self.dark.get() else "light"]
        r, st = self.root, self.style
        r.configure(bg=t["bg"])

        st.configure(".", background=t["bg"], foreground=t["fg"], bordercolor=t["border"],
                     lightcolor=t["bg"], darkcolor=t["bg"], troughcolor=t["panel"],
                     focuscolor=t["accent"], fieldbackground=t["field"], insertcolor=t["fg"])
        st.configure("TFrame", background=t["bg"])
        st.configure("Panel.TFrame", background=t["panel"])
        st.configure("TLabel", background=t["bg"], foreground=t["fg"])
        st.configure("Panel.TLabel", background=t["panel"], foreground=t["fg"])
        st.configure("Hint.TLabel", background=t["bg"], foreground=t["muted"], font=("TkDefaultFont", 14))
        st.configure("TSeparator", background=t["border"])

        st.configure("TButton", background=t["btn"], foreground=t["fg"], bordercolor=t["border"],
                     lightcolor=t["btn"], darkcolor=t["btn"], padding=(10, 5))
        st.map("TButton", background=[("pressed", t["btn_hover"]), ("active", t["btn_hover"])],
               lightcolor=[("pressed", t["btn_hover"]), ("active", t["btn_hover"])],
               darkcolor=[("pressed", t["btn_hover"]), ("active", t["btn_hover"])])

        for name in ("TCheckbutton", "TRadiobutton"):
            st.configure(name, background=t["bg"], foreground=t["fg"], indicatorbackground=t["field"],
                         indicatorforeground=t["fg"], upperbordercolor=t["border"],
                         lowerbordercolor=t["border"])
            st.map(name, background=[("active", t["bg"])],
                   foreground=[("active", t["fg"])],
                   indicatorbackground=[("selected", t["accent"]), ("!selected", t["field"])],
                   indicatorcolor=[("selected", t["accent"]), ("!selected", t["field"])])

        st.configure("TEntry", fieldbackground=t["field"], foreground=t["fg"], insertcolor=t["fg"],
                     bordercolor=t["border"])
        st.configure("TCombobox", fieldbackground=t["field"], background=t["btn"], foreground=t["fg"],
                     arrowcolor=t["fg"], bordercolor=t["border"], selectbackground=t["accent"],
                     selectforeground=t["accent_fg"])
        st.map("TCombobox", fieldbackground=[("readonly", t["field"])],
               foreground=[("readonly", t["fg"])])
        st.configure("TSpinbox", fieldbackground=t["field"], background=t["btn"], foreground=t["fg"],
                     arrowcolor=t["fg"], bordercolor=t["border"])
        st.configure("TScrollbar", background=t["btn"], troughcolor=t["panel"], bordercolor=t["panel"],
                     arrowcolor=t["fg"], lightcolor=t["btn"], darkcolor=t["btn"])
        st.map("TScrollbar", background=[("active", t["btn_hover"])])
        st.configure("Fine.Horizontal.TProgressbar", thickness=6, troughcolor=t["field"],
                     background=t["accent"], bordercolor=t["field"], lightcolor=t["accent"],
                     darkcolor=t["accent"])
        st.configure("Accent.TButton", background=t["accent"], foreground=t["accent_fg"],
                     bordercolor=t["accent"], lightcolor=t["accent"], darkcolor=t["accent"],
                     padding=(10, 5))
        st.map("Accent.TButton", background=[("active", t["accent"]), ("pressed", t["accent"])],
               foreground=[("active", t["accent_fg"])])

        r.option_add("*TCombobox*Listbox.background", t["field"])
        r.option_add("*TCombobox*Listbox.foreground", t["fg"])
        r.option_add("*TCombobox*Listbox.selectBackground", t["accent"])
        r.option_add("*TCombobox*Listbox.selectForeground", t["accent_fg"])

        self.tabbar.restyle()
        for tab in self._tabs:
            tab.apply_theme()
        set_dark_titlebar(r, self.dark.get())

    def toggle_theme(self):
        self.apply_theme()
        self.cfg["theme"] = "dark" if self.dark.get() else "light"
        save_config(self.cfg)

    def refresh_previews(self):
        self.cfg.update(header_footer=bool(self.hf.get()))
        save_config(self.cfg)
        for tab in self._tabs:
            tab.relayout()
            tab.refresh_thumbs()

    def toggle_hf(self):
        """Show/print the browser-style header & footer; refresh every preview."""
        self.refresh_previews()

    def toggle_thumbs(self):
        for tab in self._tabs:
            tab.set_side_visible(self.show_thumbs.get())
        self.cfg["thumbs"] = bool(self.show_thumbs.get())
        save_config(self.cfg)

    # ---------------- tabs ----------------
    def tabs(self):
        return list(self._tabs)

    def current(self):
        return self._current

    def add_tab(self, path, doc, source=None, title=None, is_image=False, select=True):
        tab = DocTab(self.content, self, path, doc, source, title, is_image)
        self._tabs.append(tab)
        self.tabbar.add(tab, tab.name)
        self.hint.place_forget()
        if select or self._current is None:
            self.select_tab(tab)
        self.refresh_previews()              # page numbers depend on the tabs' order
        return tab

    def select_tab(self, tab):
        if tab is self._current:
            return
        if self._current is not None:
            self._current.pack_forget()
        self._current = tab
        tab.pack(fill="both", expand=True)
        self.tabbar.restyle()

    def cycle_tab(self, step):
        if len(self._tabs) > 1 and self._current in self._tabs:
            i = (self._tabs.index(self._current) + step) % len(self._tabs)
            self.select_tab(self._tabs[i])

    def close_tab(self, tab=None):
        tab = tab or self._current
        if tab is None or tab not in self._tabs:
            return
        idx = self._tabs.index(tab)
        was_current = tab is self._current
        for job in [j for j in self._jobs if j.tab is tab]:     # stop its downloads
            job.cancel.set()
            job.finished = True
            self._jobs.remove(job)
        self._tabs.remove(tab)
        self.tabbar.remove(tab)
        tab.pack_forget()
        tab.destroy()
        try:
            tab.doc.close()
        except Exception:
            pass
        if was_current:
            self._current = None
            if self._tabs:
                self.select_tab(self._tabs[min(idx, len(self._tabs) - 1)])
        if not self._tabs:
            self.hint.place(relx=0.5, rely=0.5, anchor="center")
        self.tabbar.restyle()
        self.refresh_previews()

    def close_all_tabs(self):
        if not self._tabs:
            return
        if len(self._tabs) > 1 and not messagebox.askyesno(
                "Close all tabs", f"Close all {len(self._tabs)} tabs?\n\n"
                "Images you added to a document will be discarded."):
            return
        for tab in list(self._tabs):
            self.close_tab(tab)

    # ---------------- adding content ----------------
    def add_files(self, paths, sources=None):
        """sources: optional {local path: web address} for files a browser handed over."""
        errors = []
        for p in paths:
            p = str(p)
            if os.path.isdir(p):
                continue
            try:
                doc = load_as_pdf(p)
            except Exception as e:
                errors.append(f"{Path(p).name}: {e}")
                continue
            web = (sources or {}).get(p)
            name, source = (url_to_name(web, Path(p).suffix or ".jpg"), web) if web else (p, None)
            title = (image_title(Path(name).name, image_pixel_size(path=p)) if is_image(p) else None)
            self.add_tab(name, doc, source, title, is_image(p))
        if errors:
            messagebox.showerror("Could not open", "\n".join(errors))

    def add_dialog(self):
        paths = filedialog.askopenfilenames(title="Add files", filetypes=FILE_TYPES)
        if paths:
            self.add_files(paths)

    def on_drop(self, event):
        """Local images join the current tab's document; other files open in new tabs;
        links (e.g. an image dragged from a browser) are downloaded first."""
        now = time.monotonic()
        if str(event.data) == self._last_drop[0] and now - self._last_drop[1] < 1.5:
            return                                   # the same drop delivered twice - ignore the repeat
        self._last_drop = (str(event.data), now)
        files, urls = [], []
        for item in self.root.tk.splitlist(event.data):
            if item.lower().startswith("file://"):
                item = urllib.request.url2pathname(urllib.parse.urlparse(item).path)
            if os.path.exists(item):
                if not os.path.isdir(item):
                    files.append(item)
            else:
                urls += URL_RE.findall(item)
        urls = list(dict.fromkeys(urls))  # de-duplicate, keep order

        # A browser often hands over a temporary local copy AND the image's web address.
        # Use the copy, take the web address for the header/footer, and NEVER download the
        # link as well - that would add the same picture twice.
        sources = {}
        if files:
            sources = dict(zip(files, urls))
            urls = []

        tab = self.current()
        images = [p for p in files if is_image(p)]
        others = [p for p in files if not is_image(p)]
        if others:
            self.add_files(others, sources)
        if images:
            self.add_images_to_current(images, fallback_to_new_tab=not tab and not others,
                                       sources=sources, target=tab)
        if urls:
            self.add_from_urls(urls, target=tab)

    # ---- links (an image dragged out of a browser arrives as a link) ----
    def add_from_urls(self, urls, target=None):
        """Download links. Images always go into `target` - the tab they were dropped on - even
        if you switch to another tab while they download. PDF links open in a new tab."""
        if target is not None and target not in self._tabs:
            target = None
        for url in urls:
            name = url_to_name(url, ".jpg")
            if looks_like_pdf(url):
                host = self.add_tab(url_to_name(url, ".pdf"), pymupdf.open(), url)
            else:
                if target is None:       # nothing was open: make the tab now so progress has a home
                    target = self.add_tab(name, pymupdf.open(), url, None, True)
                host = target
            job = DownloadJob(url, name, host)
            host.add_download_row(job)
            self._jobs.append(job)
            self._update_busy(host)
            self._start_job(job)
        self._ensure_polling()

    def _start_job(self, job):
        threading.Thread(target=self._run_download, args=(job,), daemon=True).start()

    def _run_download(self, job):
        """Runs on a worker thread: only talks to the UI through the event queue."""
        ev = self._events
        with self._slots:
            if job.cancel.is_set():
                ev.put(("cancelled", job))
                return
            try:
                data, ctype = fetch_url(
                    job.url,
                    on_progress=lambda d, t: ev.put(("progress", job, d, t)),
                    on_status=lambda s: ev.put(("status", job, s)),
                    cancel=job.cancel)
                ev.put(("done", job, data, ctype))
            except DownloadCancelled:
                ev.put(("cancelled", job))
            except Exception as e:
                ev.put(("error", job, explain_download_error(e)))

    def _ensure_polling(self):
        if not self._polling:
            self._polling = True
            self.root.after(60, self._poll_events)

    def _poll_events(self):
        try:
            while True:
                self._handle_event(self._events.get_nowait())
        except queue.Empty:
            pass
        if any(not j.finished for j in self._jobs):
            self.root.after(60, self._poll_events)
        else:
            self._polling = False

    def _handle_event(self, ev):
        kind, job = ev[0], ev[1]
        if job not in self._jobs or job.tab not in self._tabs:
            return                                          # its tab was closed
        row = job.row
        if kind == "progress" and row:
            row.set_progress(ev[2], ev[3])
        elif kind == "status" and row:
            row.set_status(ev[2])
        elif kind == "done":
            self._finish_job(job, ev[2], ev[3])
        elif kind == "error":
            job.finished = True
            if row:
                row.set_failed(ev[2])
            self._update_busy(job.tab)
        elif kind == "cancelled":
            self._drop_job(job)

    def _drop_job(self, job):
        job.finished = True
        if job in self._jobs:
            self._jobs.remove(job)
        if job.tab in self._tabs:
            job.tab.remove_download_row(job)
            self._update_busy(job.tab)

    def _finish_job(self, job, data, ctype):
        """Put the downloaded file into the tab it was dropped on."""
        tab = job.tab
        job.finished = True
        if job.row:
            job.row.set_status("Adding to document…")
        try:
            if data[:5] == b"%PDF-" or ctype == "application/pdf":
                pdf = pymupdf.open(stream=data, filetype="pdf")
                if len(tab.doc) == 0:                       # placeholder tab made for this link
                    tab.fill_from_pdf(pdf, job.url, url_to_name(job.url, ".pdf"))
                else:                                       # a PDF behind an image-looking link
                    self.add_tab(url_to_name(job.url, ".pdf"), pdf, job.url, select=False)
            else:
                tab.append_images([make_image_item(data=data, name=job.name, source=job.url)])
        except Exception as e:
            if job.row:
                job.row.set_failed(f"could not use it: {e}")
            self._update_busy(tab)
            return
        self._drop_job(job)

    def cancel_download(self, job):
        """Cancel a running download, or dismiss a failed one."""
        if job.finished:
            self._drop_job(job)
        else:
            job.cancel.set()                                 # worker answers with 'cancelled'

    def retry_download(self, job):
        if job not in self._jobs or not job.finished or not job.row:
            return
        job.cancel = threading.Event()
        job.finished = False
        job.row.reset()
        self._update_busy(job.tab)
        self._start_job(job)
        self._ensure_polling()

    def _update_busy(self, tab):
        """Mark tabs that still have downloads running with a small arrow on the tab."""
        busy = any(j.tab is tab and not j.finished for j in self._jobs)
        self.tabbar.set_label(tab, ("⬇ " if busy else "") + tab.name)

    def add_images_to_current(self, images, fallback_to_new_tab=True, sources=None, target=None):
        tab = target if target in self._tabs else self.current()
        if tab is None:
            if fallback_to_new_tab:
                self.add_files(images, sources)
            return
        try:
            items = []
            for p in images:
                web = (sources or {}).get(p)
                name = url_to_name(web, Path(p).suffix or ".jpg") if web else None
                items.append(make_image_item(path=p, name=name, source=web))
            tab.append_images(items)
        except Exception as e:
            messagebox.showerror("Could not add image", str(e))

    # ---------------- view ----------------
    def set_zoom(self, z):
        self.zoom = min(4.0, max(0.25, z))
        self.zoom_lbl.configure(text=f"{round(self.zoom * 100)}%")
        for t in self._tabs:
            t.relayout()

    def on_wheel(self, event, direction=None):
        tab = self.current()
        if not tab:
            return
        if direction is None:
            direction = event.delta if IS_MAC else event.delta / 120
        units = -int(round(direction * 3)) or (-3 if direction > 0 else 3)

        try:
            under = self.root.winfo_containing(event.x_root, event.y_root)
        except (KeyError, tk.TclError):
            under = None
        if under is tab.tcanvas:                      # wheel over the page panel scrolls it
            tab.tcanvas.yview_scroll(units, "units")
        elif event.state & 0x4:                       # Ctrl + wheel = zoom
            self.set_zoom(self.zoom * (1.1 if direction > 0 else 1 / 1.1))
        else:
            tab.scroll(units)

    # ---------------- printing ----------------
    def open_print(self):
        if self._printing:
            messagebox.showinfo("Printing", "A print job is still being sent. Please wait for it to finish.")
            return
        if not self._tabs:
            messagebox.showinfo("Nothing to print", "Add some files first.")
            return
        PrintDialog(self)

    def _print_docs(self, scope):
        docs = self.tabs() if scope == "all" else ([self.current()] if self.current() else [])
        return [t for t in docs if t is not None and len(t.doc)]    # skip tabs still downloading

    def job_summary(self, scope, pad_sheets, duplex):
        """Plain-text description of what the job will contain (shown in the Print dialog)."""
        docs = self._print_docs(scope)
        if not docs:
            return "There are no pages to print yet."
        pages = blanks = 0
        lines = []
        for i, t in enumerate(docs):
            if i > 0 and pad_sheets and duplex != "one" and pages % 2 == 1:
                pages += 1
                blanks += 1
            pages += len(t.doc)
            lines.append(f"{i + 1}. {_shorten(t.name, 48)}  -  {len(t.doc)} page(s)")
        sheets = pages if duplex == "one" else (pages + 1) // 2
        if len(lines) > 6:
            lines = lines[:6] + [f"... and {len(lines) - 6} more"]
        total = f"Total: {pages} page(s)" + (f" (including {blanks} blank)" if blanks else "")
        return "\n".join(lines + [f"{total} = {sheets} sheet(s)", f"Method: {print_method_name()}"])

    def build_print_job(self, scope, pad_sheets=True, duplex="long"):
        """Merge the chosen tabs into ONE document and check it page by page.
        Returns (document, title). All PyMuPDF work happens here, on the main thread."""
        docs = self._print_docs(scope)
        if not docs:
            raise ValueError("There are no pages to print yet.")
        out = pymupdf.open()
        blanks = 0
        for i, t in enumerate(docs):
            if i > 0 and pad_sheets and duplex != "one" and out.page_count % 2 == 1:
                last = out[-1].rect
                out.new_page(width=last.width, height=last.height)
                blanks += 1
            src = t.decorated_copy() if t.any_decor() else t.doc
            before = out.page_count
            out.insert_pdf(src)
            added = out.page_count - before
            if src is not t.doc:
                src.close()
            if added != len(t.doc):
                out.close()
                raise RuntimeError(f"Internal check failed for '{t.name}': expected "
                                   f"{len(t.doc)} page(s) but {added} were added. Nothing was printed.")
        expected = sum(len(t.doc) for t in docs) + blanks
        if out.page_count != expected:
            out.close()
            raise RuntimeError(f"Internal check failed: the job has {out.page_count} page(s) "
                               f"but {expected} were expected. Nothing was printed.")
        return out, ("Combined document" if scope == "all" else docs[0].name)

    def _save_pdf(self, doc, title):
        """Write the (merged) document straight to a PDF file - vector quality, no printer needed."""
        initial = ("Combined document.pdf" if title.startswith("Combined")
                   else f"{Path(title).stem} (printed).pdf")
        path = filedialog.asksaveasfilename(parent=self.root, title="Save as PDF",
                                            defaultextension=".pdf", initialfile=initial,
                                            filetypes=[("PDF", "*.pdf")])
        try:
            if path:
                doc.save(path, garbage=3, deflate=True)
                messagebox.showinfo("Saved", f"Saved {doc.page_count} page(s) to:\n{path}")
        except Exception as e:
            messagebox.showerror("Save failed", str(e))
        finally:
            doc.close()

    def print_job(self, printer, scope, duplex, copies, pad=True, to_pdf=False):
        if self._printing:
            messagebox.showinfo("Printing", "A print job is still being sent. Please wait for it to finish.")
            return
        # 1. build and verify the job (main thread)
        try:
            job_doc, title = self.build_print_job(scope, pad, duplex)
        except ValueError as e:
            messagebox.showinfo("Nothing to print", str(e))
            return
        except RuntimeError as e:
            log_print(f"BUILD FAILED: {e}")
            messagebox.showerror("Print failed", str(e))
            return
        if to_pdf or "pdf" in printer.lower():     # e.g. "Microsoft Print to PDF"
            self._save_pdf(job_doc, title)
            return
        if not printer.strip():
            job_doc.close()
            messagebox.showerror("No printer", "Choose a printer first.")
            return

        # 2. write the job to ONE temporary file; that exact file is what gets printed
        stamp = time.strftime("%H%M%S")
        unique = f"{title} [{stamp}]"
        tmpdir = tempfile.mkdtemp(prefix="docprinter_")
        pdf_path = os.path.join(tmpdir, f"DocPrinter-{stamp}.pdf")
        pages = job_doc.page_count
        try:
            job_doc.save(pdf_path, garbage=3, deflate=True)
            job_doc.close()
            check = pymupdf.open(pdf_path)
            ok = check.page_count == pages
            check.close()
            if not ok:
                raise RuntimeError("the saved print file does not have the expected number of pages")
        except Exception as e:
            shutil.rmtree(tmpdir, ignore_errors=True)
            log_print(f"PREPARE FAILED: {e}")
            messagebox.showerror("Print failed", f"Could not prepare the document:\n{e}")
            return

        log_print(f"JOB {unique!r}: printer={printer!r} duplex={duplex} copies={copies} "
                  f"pages={pages} method={print_method_name()}")
        self._printing = True
        self._print_result = None
        self._print_dir = tmpdir
        self._print_pages = pages
        self._print_printer = printer
        self.root.title("Doc Printer - sending to printer…")

        # 3. send it
        if not IS_WIN:
            self._print_in_thread(lambda: print_cups(pdf_path, printer, duplex, copies, unique))
            return
        exe = find_sumatra()
        if exe:
            def sumatra_job():
                print_sumatra(exe, pdf_path, printer, duplex, copies)
                return windows_queue_check(printer, [os.path.basename(pdf_path)])
            self._print_in_thread(sumatra_job)
        else:
            self._print_gdi_flow(pdf_path, printer, duplex, copies, unique)

    def _print_gdi_flow(self, pdf_path, printer, duplex, copies, unique):
        """Built-in Windows printing. Pages are rendered on the main thread (PyMuPDF is not
        thread-safe) while a modal progress window keeps the app responsive."""
        progress = PrintProgress(self)
        names = []
        try:
            for n in range(copies):
                name = unique if copies == 1 else f"{unique} copy {n + 1}"
                names.append(name)
                label = f"Copy {n + 1} of {copies}: " if copies > 1 else ""
                print_gdi(pdf_path, printer, duplex, name, progress, label)
        except PrintCancelled:
            self._print_result = ("info", "Print", "Printing was cancelled.")
        except ImportError as e:
            self._print_result = ("error", "Print failed",
                                  f"Missing module: {e.name}\nInstall it with:  pip install pywin32 pillow")
        except Exception as e:
            log_print(traceback.format_exc())
            self._print_result = ("error", "Print failed",
                                  f"{e}\n\nDetails were saved to:\n{PRINT_LOG}")
        finally:
            try:
                progress.grab_release()
            except tk.TclError:
                pass
            progress.destroy()
        if self._print_result is not None:            # cancelled or failed: report straight away
            self._poll_print()
            return
        # handed to Windows: watch the queue in a background thread (it does not touch PyMuPDF)
        self._print_in_thread(lambda: windows_queue_check(printer, names))

    def _print_in_thread(self, step):
        """Run a job step that does NOT use PyMuPDF on a background thread, then report."""
        def worker():
            try:
                note = step() or ""
                self._print_result = ("info", "Print", (
                    f"Sent {self._print_pages} page(s) to {self._print_printer}.\n{note}").strip())
            except PrintProblem as e:
                self._print_result = ("warning", "Check the printer", str(e))
            except ImportError as e:
                self._print_result = ("error", "Print failed",
                                      f"Missing module: {e.name}\nInstall it with:  pip install pywin32 pillow")
            except Exception as e:
                log_print(traceback.format_exc())
                self._print_result = ("error", "Print failed",
                                      f"{e}\n\nDetails were saved to:\n{PRINT_LOG}")

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(200, self._poll_print)

    def _poll_print(self):
        """Wait (without blocking the window) for the print thread, then show the outcome."""
        if self._print_result is None:
            self.root.after(200, self._poll_print)
            return
        kind, title, message = self._print_result
        self._print_result = None
        self._printing = False
        self.root.title("Doc Printer")
        if self._print_dir:
            shutil.rmtree(self._print_dir, ignore_errors=True)
            self._print_dir = None
        log_print(f"RESULT {kind}: {message}")
        {"info": messagebox.showinfo, "warning": messagebox.showwarning,
         "error": messagebox.showerror}[kind](title, message)

    def _undo_shortcut(self, event):
        if isinstance(event.widget, (ttk.Entry, tk.Entry)):
            return
        if self._current is not None:
            self._current.undo_delete()

    def _on_close(self):
        for job in self._jobs:
            job.cancel.set()
        self.root.destroy()

    def run(self):
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        # Allow `python doc_printer.py a.pdf b.pdf` to open files on launch
        if len(sys.argv) > 1:
            self.root.after(100, lambda: self.add_files(sys.argv[1:]))
        self.root.mainloop()


if __name__ == "__main__":
    App().run()
