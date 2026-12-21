"""Browser glue for pdf2xlsx.py (unchanged copy of the CLI, v0.1.17 + light-gray rule fix, pdf2xlsx-checksum#17).

pypdfium2 is only used to render pages for OCR, which Pyodide cannot do. The stub below hands
pdf2xlsx the scanned page image taken out of the PDF instead, and pdf2xlsx.ocr_words is replaced by
word boxes measured in the browser (Tesseract.js, opt-in). Without the opt-in the CLI runs with
--ocr off, exactly as before.
"""
import contextlib
import io
import json
import sys
import types

from PIL import Image

SCANS = {}
WORDS = {}
_current = [None]


class _Page:
    def __init__(self, i):
        self.i = i

    def render(self, scale=1):
        return self

    def to_pil(self):
        _current[0] = self.i
        return SCANS.get(self.i) or Image.new("RGB", (200, 200), "white")


if "pypdfium2" not in sys.modules:
    stub = types.ModuleType("pypdfium2")

    class PdfDocument:
        def __init__(self, *args, **kwargs):
            pass

        def __getitem__(self, i):
            return _Page(i)

    setattr(stub, "PdfDocument", PdfDocument)
    sys.modules["pypdfium2"] = stub

import pdfplumber
from openpyxl import load_workbook

import pdf2xlsx

pdf2xlsx.ocr_words = lambda pil, lang: WORDS.get(_current[0], [])


def page_count(path):
    with pdfplumber.open(path) as pdf:
        return len(pdf.pages)


def page_image(page):
    if not page.images:
        return None
    im = max(page.images, key=lambda m: m["width"] * m["height"])
    stream = im["stream"]
    filters = [f[0].name if hasattr(f[0], "name") else str(f[0]) for f in stream.get_filters()]
    if filters and filters[-1] in ("DCTDecode", "JPXDecode"):
        pil = Image.open(io.BytesIO(stream.get_rawdata()))
    else:
        w, h = stream["Width"], stream["Height"]
        data = stream.get_data()
        mode = {w * h: "L", w * h * 3: "RGB", w * h * 4: "CMYK"}.get(len(data))
        if mode is None:
            return None
        pil = Image.frombytes(mode, (w, h), data)
    dpi = pil.width / (float(im["width"]) / 72)
    target = min(max(dpi, 200), 300)
    if abs(target - dpi) > 1:
        pil = pil.resize((round(pil.width * target / dpi), round(pil.height * target / dpi)), Image.Resampling.LANCZOS)
    return pil.convert("RGB")


def scan_images(path, pages):
    SCANS.clear()
    out, unreadable = [], []
    with pdfplumber.open(path) as pdf:
        for i in pdf2xlsx.parse_pages(pages or None, len(pdf.pages)):
            page = pdf.pages[i]
            if len((page.extract_text() or "").strip()) >= 30:
                continue
            pil = page_image(page)
            if pil is None:
                unreadable.append(i + 1)
                continue
            SCANS[i] = pdf2xlsx.deskew(pil)[0]
            SCANS[i].save(f"/tmp/scan-{i + 1}.png")
            out.append(i + 1)
    return json.dumps({"pages": out, "unreadable": unreadable})


def convert(path, out, pages, single_sheet, unruled=False, words=""):
    with pdfplumber.open(path) as pdf:
        picked = pdf2xlsx.parse_pages(pages or None, len(pdf.pages))
        no_text = [i + 1 for i in picked if len((pdf.pages[i].extract_text() or "").strip()) < 30]
    WORDS.clear()
    ocr = bool(words)
    if ocr:
        WORDS.update({int(k) - 1: v for k, v in json.loads(words).items()})
        for i in list(SCANS):
            if i not in WORDS:
                del SCANS[i]
    argv = ["pdf2xlsx", path, out, "--ocr", "auto" if ocr and SCANS else "off"]
    if pages:
        argv += ["--pages", pages]
    if single_sheet:
        argv.append("--single-sheet")
    if unruled:
        argv.append("--unruled")
    buf = io.StringIO()
    saved = sys.argv
    sys.argv = argv
    try:
        with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(io.StringIO()):
            pdf2xlsx.main()
    finally:
        sys.argv = saved
    ocr_pages = sorted(i + 1 for i in SCANS) if ocr else []
    if ocr_pages:
        mark_ocr_for_review(out)
    wb = load_workbook(out, read_only=True)
    checks = [[v for v in row] for row in wb["검산"].iter_rows(values_only=True)]
    preview = None
    if len(wb.sheetnames) > 1:
        name = wb.sheetnames[1]
        rows = [list(row) for row in wb[name].iter_rows(max_row=12, max_col=12, values_only=True)]
        width = max((i + 1 for row in rows for i, v in enumerate(row) if v is not None), default=0)
        preview = {"sheet": name, "rows": [row[:width] for row in rows]}
    return json.dumps({
        "summary": buf.getvalue().strip(),
        "pages": [i + 1 for i in picked],
        "noText": no_text,
        "ocrPages": ocr_pages,
        "sheets": wb.sheetnames,
        "checks": checks,
        "preview": preview,
        "version": pdf2xlsx.__version__,
    }, ensure_ascii=False, default=str)


def mark_ocr_for_review(out):
    """Browser OCR is a beta: its tables never count as OK, whatever the token comparison says."""
    wb = load_workbook(out)
    for row in wb["검산"].iter_rows(min_row=2):
        if str(row[2].value).startswith("ocr"):
            row[11].value = "확인 필요"
            row[13].value = "브라우저 OCR(베타): 원본과 눈으로 대조 / browser OCR beta: compare with the scan"
    wb.save(out)
