"""Browser glue for pdf2xlsx.py (unchanged copy of the CLI, v0.1.16).

pypdfium2 is only used to render pages for OCR. OCR is not available in the
browser, so the module is replaced by a stub and the CLI runs with --ocr off.
"""
import contextlib
import io
import json
import sys
import types

if "pypdfium2" not in sys.modules:
    stub = types.ModuleType("pypdfium2")

    class PdfDocument:
        def __init__(self, *args, **kwargs):
            pass

        def __getitem__(self, i):
            raise RuntimeError("OCR is not available in the browser demo")

    setattr(stub, "PdfDocument", PdfDocument)
    sys.modules["pypdfium2"] = stub

import pdfplumber
from openpyxl import load_workbook

import pdf2xlsx


def page_count(path):
    with pdfplumber.open(path) as pdf:
        return len(pdf.pages)


def convert(path, out, pages, single_sheet, unruled=False):
    with pdfplumber.open(path) as pdf:
        picked = pdf2xlsx.parse_pages(pages or None, len(pdf.pages))
        no_text = [i + 1 for i in picked if len((pdf.pages[i].extract_text() or "").strip()) < 30]
    argv = ["pdf2xlsx", path, out, "--ocr", "off"]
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
        with contextlib.redirect_stdout(buf):
            pdf2xlsx.main()
    finally:
        sys.argv = saved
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
        "sheets": wb.sheetnames,
        "checks": checks,
        "preview": preview,
        "version": pdf2xlsx.__version__,
    }, ensure_ascii=False, default=str)
