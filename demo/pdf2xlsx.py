#!/usr/bin/env python3
"""pdf2xlsx: PDF tables -> clean .xlsx with a checksum sheet (MIT License).

usage: pdf2xlsx.py IN.pdf OUT.xlsx [--ocr auto|force|off] [--pages 1-3,7] [--dpi 300] [--single-sheet] [--unruled]

- one sheet per table (T01_p3 ...), header row kept, merged cells kept as Excel merges
- numbers typed as numbers: 1,234 / -1,234 / (1,234) / △1,234 / 1,234원 / 12.5%
- text pages: pdfplumber ruled-table detection (lines strategy); --unruled adds statement-style
  tables (one rule under the header, columns from word gaps) on pages with no ruled table
- scanned pages (no text layer, or --ocr force): render -> ruling-line grid from pixels
  -> OCR words (macOS Vision via ocrmac; tesseract kor+eng fallback) -> cells
- 검산 sheet: per table rows/cols, numeric cell count + sum, numeric tokens + sum read
  from the PDF text (or OCR text) inside the table box, and a match flag; column sums.
"""
import argparse, re, sys
from collections import Counter

import pdfplumber
import pypdfium2 as pdfium
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

__version__ = "0.1.19"

NUM_RE = re.compile(r"^(?P<neg>[-−△▲(]?)\s*(?P<cur>[₩$]?)\s*(?P<num>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)\s*(?P<close>\)?)\s*(?P<unit>%|원|천원|백만원)?$")


def parse_number(s):
    if s is None:
        return None
    t = re.sub(r"(?<=\d)\s*,\s*(?=\d)", ",", s.strip().replace("\u00a0", " "))
    if not t:
        return None
    m = NUM_RE.match(t)
    if not m:
        return None
    num = m.group("num")
    if len(num) > 1 and num[0] == "0" and "." not in num:
        return None
    if m.group("neg") == "(" and not m.group("close"):
        return None
    v = float(num.replace(",", ""))
    if m.group("neg") in ("-", "−", "△", "(") :
        v = -v
    if v.is_integer() and "." not in num:
        v = int(v)
    if m.group("unit") == "%":
        return (v / 100, True)
    return (v, False)


CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def clean(s):
    if s is None:
        return ""
    s = s.replace("\x01", " ").replace("\u00a0", " ")
    return re.sub(r"[ \t]*\n[ \t]*", " ", s).strip() if len(s) < 40 else s.strip()


def join_touching_numbers(words, max_gap=0.5):
    """Join number pieces that pdfplumber split at a space although the glyphs touch ("4" + "12.6" -> "412.6")."""
    out = []
    for w in words:
        prev = out[-1] if out else None
        if (
            prev is not None
            and abs(w["top"] - prev["top"]) < 1
            and w["x0"] - prev["x1"] <= max_gap
            and re.fullmatch(r"\d+", prev["text"])
            and parse_number(w["text"])
            and parse_number(prev["text"] + w["text"])
        ):
            out[-1] = {**prev, "text": prev["text"] + w["text"], "x1": w["x1"]}
        else:
            out.append(w)
    return out


def numeric_tokens(words):
    joined = []
    for w in words:
        if joined and re.match(r"^,\d{3}", w) and re.search(r"\d$", joined[-1]):
            joined[-1] += w
        else:
            joined.append(w)
    out = []
    for w in joined:
        p = parse_number(w)
        if p and not p[1]:
            out.append(p[0])
    return out
def grid_from_cells(cells):
    xs = sorted({round(c[0], 1) for c in cells} | {round(c[2], 1) for c in cells})
    ys = sorted({round(c[1], 1) for c in cells} | {round(c[3], 1) for c in cells})

    def snap(vals, tol=2.0):
        out = []
        for v in vals:
            if not out or v - out[-1] > tol:
                out.append(v)
        return out

    return snap(xs), snap(ys)


def idx(edges, v, tol=2.5):
    best = min(range(len(edges)), key=lambda i: abs(edges[i] - v))
    return best if abs(edges[best] - v) <= tol else None


def line_bands(words, ys, tol=3.0):
    bands = []
    for r in range(len(ys) - 1):
        cs = sorted((w["top"] + w["bottom"]) / 2 for w in words if ys[r] <= (w["top"] + w["bottom"]) / 2 < ys[r + 1])
        lines = []
        for c in cs:
            if not lines or c - lines[-1][-1] > tol:
                lines.append([c])
            else:
                lines[-1].append(c)
        cuts = [ys[r]] + [(a[-1] + b[0]) / 2 for a, b in zip(lines, lines[1:])] + [ys[r + 1]]
        bands.append(cuts)
    return bands


def open_side_bbox(page, bbox, min_gap=12):
    """Widen a table box whose horizontal rules run past it with no outer vertical border
    (e.g. a row-label column drawn without a left border), so that column is not dropped."""
    x0, top, x1, bottom = bbox
    hs = [e for e in page.horizontal_edges if top - 1 <= e["top"] <= bottom + 1 and e["x1"] > x0 + 1 and e["x0"] < x1 - 1]
    if len(hs) < 2:
        return bbox
    lo = min(e["x0"] for e in hs)
    hi = max(e["x1"] for e in hs)
    nx0 = lo if x0 - lo >= min_gap else x0
    nx1 = hi if hi - x1 >= min_gap else x1
    return (nx0, top, nx1, bottom)


def text_tables(page):
    res = []
    for tb in page.find_tables({"vertical_strategy": "lines", "horizontal_strategy": "lines"}):
        cells = [c for c in tb.cells if c]
        if len(cells) < 2:
            continue
        xs, ys = grid_from_cells(cells)
        if len(ys) < 2 or len(xs) < 2:
            continue
        bbox = open_side_bbox(page, tb.bbox) if len(xs) >= 4 and len(ys) >= 4 else tb.bbox
        if bbox != tb.bbox:
            xs = sorted(set(xs) | {bbox[0], bbox[2]})
        words = join_touching_numbers(page.crop(bbox, strict=False).extract_words())
        if len(xs) == 2:
            grid, merges = columns_from_words(page, tb.bbox, ys)
        else:
            grid, merges = place_words(words, xs, ys, cells)
            grid, merges = split_multi_value_columns(grid, merges)
        grid, merges = prune(grid, merges)
        if len(grid) < 2:
            continue
        res.append({"grid": grid, "merges": merges, "bbox": bbox, "src_words": [w["text"] for w in words], "mode": "text"})
    return res


def text_lines(words, line_tol=3.0):
    lines = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if lines and abs(w["top"] - lines[-1][0]["top"]) <= line_tol:
            lines[-1].append(w)
        else:
            lines.append([w])
    return lines


def unruled_grid(lines, seps):
    nc = len(seps) - 1
    grid = []
    for line in lines:
        row = [[] for _ in range(nc)]
        for w in sorted(line, key=lambda w: w["x0"]):
            cx = (w["x0"] + w["x1"]) / 2
            row[next((i for i in range(nc) if seps[i] <= cx < seps[i + 1]), nc - 1)].append(w["text"])
        cells = [" ".join(c) for c in row]
        # A wrapped memo: no first-column value and no number, so it continues the row above.
        if grid and not cells[0] and not any(parse_number(v) for v in cells):
            grid[-1] = [f"{a} {b}".strip() for a, b in zip(grid[-1], cells)]
        else:
            grid.append(cells)
    return grid


def unruled_continuation(page, prev, line_tol=3.0):
    """Rows at the top of a page that continue the previous page's unruled table without a new
    header or rule: same x-range, same columns, each row has a first-column value and a number."""
    x0, _, x1, _ = prev["bbox"]
    words = [w for w in join_touching_numbers(page.extract_words()) if x0 - 2 <= w["x0"] and w["x1"] <= x1 + 2]
    rows, pitch = [], None
    for line in text_lines(words, line_tol):
        cells = unruled_grid([line], prev["seps"])[0]
        is_row = bool(cells[0]) and any(parse_number(v) for v in cells[1:])
        if not rows:
            if is_row:
                rows.append(line)
            continue
        step = line[0]["top"] - rows[-1][0]["top"]
        if step > 1.5 * (pitch or prev["pitch"]) or not (is_row or not cells[0]):
            break
        pitch = pitch or step
        rows.append(line)
    if len(rows) < 2:
        return []
    # Repeat the header row so the first continued row is written as data, not as a header.
    grid = [list(prev["grid"][0])] + unruled_grid(rows, prev["seps"])
    words_in = [w for line in rows for w in line]
    bbox = (x0, rows[0][0]["top"], x1, max(w["bottom"] for w in rows[-1]))
    return [{"grid": grid, "merges": [], "bbox": bbox, "src_words": [w["text"] for w in words_in],
             "mode": "unruled", "seps": prev["seps"], "pitch": prev["pitch"]}]


def unruled_tables(page, min_width=0.4, min_gap=8, line_tol=3.0):
    """Statement-style tables: one long rule under the header, rows aligned by position only (#6).

    The header is the text line just above the rule; rows continue below it while the line pitch
    stays within 1.5x the first one. Columns are the empty x-ranges shared by every data row.
    """
    words = join_touching_numbers(page.extract_words())
    # Rules are drawn lines or hairline rectangles; the edges of a filled header box are not.
    rules = [e for e in page.lines + [r for r in page.rects if r["height"] < 2]
             if abs(e["bottom"] - e["top"]) < 2 and e["x1"] - e["x0"] >= page.width * min_width]
    res = []
    for rule in sorted(rules, key=lambda e: e["top"]):
        y = rule["top"]
        if any(b[1] <= y <= b[3] for b in (t["bbox"] for t in res)):
            continue
        above = [w for w in words if w["bottom"] <= y + 1 and rule["x0"] - 2 <= w["x0"] and w["x1"] <= rule["x1"] + 2]
        if not above:
            continue
        head_top = max(w["top"] for w in above)
        lines = [[w for w in above if abs(w["top"] - head_top) <= line_tol]]
        height = max(w["bottom"] - w["top"] for w in lines[0])
        below = sorted((w for w in words if w["top"] > y and rule["x0"] - 2 <= w["x0"] and w["x1"] <= rule["x1"] + 2),
                       key=lambda w: (w["top"], w["x0"]))
        pitch = None
        for w in below:
            prev_top = lines[-1][0]["top"]
            if len(lines) > 1 and abs(w["top"] - prev_top) <= line_tol:
                lines[-1].append(w)
                continue
            step = w["top"] - prev_top
            if step > (1.5 * pitch if pitch else 3 * height):
                break
            pitch = pitch or step
            lines.append([w])
        last = max(w["bottom"] for w in lines[-1])
        if len(lines) < 3:
            continue
        table_words = [w for line in lines for w in line]
        # Columns come from the data rows only: a centred header word over right-aligned amounts
        # leaves its own gap and would split one column into two.
        seps = gap_columns([w for line in lines[1:] for w in line], rule["x0"], rule["x1"], min_gap)
        if len(seps) < 3:
            continue
        grid = unruled_grid(lines[:1], seps) + unruled_grid(lines[1:], seps)
        if sum(bool(v) for v in grid[0]) < 2:
            continue
        # Prose or chart captions under an underline also line up; a statement has amounts on most rows.
        if sum(any(parse_number(v) for v in row) for row in grid[1:]) * 2 < len(grid) - 1:
            continue
        grid, merges = prune(grid, [])
        bbox = (rule["x0"], min(w["top"] for w in lines[0]), rule["x1"], last)
        res.append({"grid": grid, "merges": merges, "bbox": bbox, "src_words": [w["text"] for w in table_words],
                    "mode": "unruled", "seps": seps, "pitch": pitch})
    return res


def split_multi_value_columns(grid, merges):
    nc = len(grid[0]) if grid else 0
    widths = []
    for c in range(nc):
        counts = Counter()
        data_rows = 0
        for row in grid:
            toks = (row[c] or "").split()
            if toks and all(parse_number(t) or t in "-–" for t in toks):
                data_rows += 1
                counts[len(toks)] += 1
        k, n = counts.most_common(1)[0] if counts else (1, 0)
        widths.append(k if k > 1 and n >= 3 and n >= 0.6 * data_rows else 1)
    if all(w == 1 for w in widths):
        return grid, merges
    start = [sum(widths[:c]) for c in range(nc)]
    out, split_at = [], set()
    for r, row in enumerate(grid):
        new = []
        for c, v in enumerate(row):
            toks = (v or "").split()
            if widths[c] > 1 and len(toks) == widths[c]:
                new += toks
                split_at.add((r, c))
            else:
                new += [v] + [""] * (widths[c] - 1)
        out.append(new)
    shifted = []
    for r0, c0, r1, c1 in merges:
        if c0 == c1 and (r0, c0) in split_at:
            if r1 > r0:
                shifted += [(r0, start[c0] + k, r1, start[c0] + k) for k in range(widths[c0])]
        else:
            shifted.append((r0, start[c0], r1, start[c1] + widths[c1] - 1))
    return out, shifted


def place_words(words, xs, ys, cells):
    bands = line_bands(words, ys)
    rows = [y for b in bands for y in b[:-1]] + [ys[-1]]
    band_start = []
    k = 0
    for b in bands:
        band_start.append(k)
        k += len(b) - 1
    nr, nc = len(rows) - 1, len(xs) - 1
    grid = [[[] for _ in range(nc)] for _ in range(nr)]
    for w in words:
        cx, cy = (w["x0"] + w["x1"]) / 2, (w["top"] + w["bottom"]) / 2
        r = next((i for i in range(nr) if rows[i] <= cy < rows[i + 1]), None)
        c = next((i for i in range(nc) if xs[i] <= cx < xs[i + 1]), None)
        if r is not None and c is not None:
            grid[r][c].append((w["x0"], w["text"]))
    merges = []
    for c in cells:
        c0, c1, r0, r1 = idx(xs, c[0]), idx(xs, c[2]), idx(ys, c[1]), idx(ys, c[3])
        if None in (c0, c1, r0, r1) or (c1 - c0 < 2 and r1 - r0 < 2 and len(bands[r0]) == 2):
            continue
        R0, R1 = band_start[r0], band_start[r1 - 1] + len(bands[r1 - 1]) - 2
        filled = [(r, cc) for r in range(R0, R1 + 1) for cc in range(c0, c1) if grid[r][cc]]
        if len(filled) > 1 and (len({cc for _, cc in filled}) > 1 or any(parse_number(t) for r, cc in filled for _, t in grid[r][cc])):
            continue
        label_rows = {r for r, cc in filled if sum(len(t) for _, t in grid[r][cc]) > 1}
        if len(label_rows) > 1 and all(
            any(parse_number(t) for cc in range(nc) if not c0 <= cc < c1 for _, t in grid[r][cc]) for r in label_rows
        ):
            continue  # stacked row labels, each on its own data row: keep them on separate rows
        if filled:
            parts = [t for r in range(R0, R1 + 1) for cc in range(c0, c1) for t in grid[r][cc]]
            for r in range(R0, R1 + 1):
                for cc in range(c0, c1):
                    grid[r][cc] = []
            grid[R0][c0] = [(0, " ".join(t for _, t in parts))]
        if R1 > R0 or c1 - c0 > 1:
            merges.append((R0, c0, R1, c1 - 1))
    out = [[" ".join(t for _, t in sorted(cell)) for cell in row] for row in grid]
    return out, merges


def columns_from_words(page, bbox, ys):
    words = join_touching_numbers(page.crop(bbox, strict=False).extract_words())
    if not words:
        return [], []
    x0, x1 = int(bbox[0]), int(bbox[2]) + 1
    used = np.zeros(x1 - x0 + 1, bool)
    for w in words:
        used[int(w["x0"]) - x0:int(w["x1"]) - x0 + 1] = True
    seps, start = [x0], None
    for i, u in enumerate(used):
        if not u and start is None:
            start = i
        elif u and start is not None:
            if i - start >= 6 and start > 0:
                seps.append(x0 + (start + i) / 2)
            start = None
    seps.append(x1)
    nr, nc = len(ys) - 1, len(seps) - 1
    cells = [[[] for _ in range(nc)] for _ in range(nr)]
    for w in words:
        cy, cx = (w["top"] + w["bottom"]) / 2, (w["x0"] + w["x1"]) / 2
        r = next((i for i in range(nr) if ys[i] <= cy < ys[i + 1]), None)
        c = next((i for i in range(nc) if seps[i] <= cx < seps[i + 1]), nc - 1)
        if r is not None:
            cells[r][c].append(w["text"])
    grid = [[" ".join(c) for c in row] for row in cells]
    merges = [(r, 0, r, nc - 1) for r, row in enumerate(grid) if nc > 1 and row[0] and sum(bool(v) for v in row) == 1 and len(row[0]) > 12]
    return grid, merges


def prune(grid, merges):
    nr, nc = len(grid), len(grid[0]) if grid else 0
    covered = set()
    for r0, c0, r1, c1 in merges:
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                covered.add((r, c))
    keep_r = [r for r in range(nr) if any(grid[r][c] for c in range(nc))]
    keep_c = [c for c in range(nc) if any(grid[r][c] for r in range(nr))]
    if not keep_r or not keep_c:
        return [], []
    rmap = {r: i for i, r in enumerate(keep_r)}
    cmap = {c: i for i, c in enumerate(keep_c)}
    g = [[grid[r][c] for c in keep_c] for r in keep_r]
    m = []
    for r0, c0, r1, c1 in merges:
        rs = [rmap[r] for r in range(r0, r1 + 1) if r in rmap]
        cs = [cmap[c] for c in range(c0, c1 + 1) if c in cmap]
        if rs and cs and (len(rs) > 1 or len(cs) > 1):
            m.append((rs[0], cs[0], rs[-1], cs[-1]))
    return g, m
def runs(mask):
    out, start = [], None
    for i, v in enumerate(mask):
        if v and start is None:
            start = i
        elif not v and start is not None:
            out.append((start + i - 1) // 2)
            start = None
    if start is not None:
        out.append((start + len(mask) - 1) // 2)
    return out


def merge_close(vals, gap):
    out = []
    for v in vals:
        if not out or v - out[-1] > gap:
            out.append(v)
    return out


def deskew(pil):
    small = pil.convert("L").resize((pil.width // 4, pil.height // 4))
    best, best_score = 0.0, -1
    for a in np.arange(-2.0, 2.01, 0.1):
        d = np.asarray(small.rotate(a, fillcolor=255)) < 160
        score = float(np.var(d.sum(axis=1)))
        if score > best_score:
            best, best_score = float(a), score
    return pil.rotate(best, fillcolor="white") if abs(best) > 0.05 else pil, best


def gap_columns(words, x0, x1, min_gap):
    used = np.zeros(int(x1 - x0) + 2, bool)
    for w in words:
        used[max(0, int(w["x0"] - x0)):int(w["x1"] - x0) + 1] = True
    seps, start = [x0], None
    for i, u in enumerate(used):
        if not u and start is None:
            start = i
        elif u and start is not None:
            if i - start >= min_gap and start > 0:
                seps.append(x0 + (start + i) / 2)
            start = None
    seps.append(x1 + 1)
    return seps


def ocr_words(pil, lang):
    W, H = pil.size
    try:
        from ocrmac import ocrmac
        prefs = ["ko-KR", "en-US"] if "kor" in lang else ["en-US"]
        res = ocrmac.OCR(pil, language_preference=prefs, recognition_level="accurate").recognize()
        out = []
        for text, _conf, (x, y, w, h) in res:
            x0, top = x * W, (1 - y - h) * H
            parts = text.split()
            total = sum(len(p) for p in parts) + len(parts) - 1
            cur = x0
            for p in parts:
                pw = w * W * len(p) / max(total, 1)
                out.append({"x0": cur, "x1": cur + pw, "top": top, "bottom": top + h * H, "text": p})
                cur += pw + w * W / max(total, 1)
        return out
    except ImportError:
        import pytesseract
        data = pytesseract.image_to_data(pil, lang=lang, config="--psm 6", output_type=pytesseract.Output.DICT)
        return [
            {"x0": data["left"][i], "x1": data["left"][i] + data["width"][i], "top": data["top"][i], "bottom": data["top"][i] + data["height"][i], "text": data["text"][i].strip()}
            for i in range(len(data["text"]))
            if data["text"][i].strip() and float(data["conf"][i]) > 10
        ]


def fix_ocr_number(s):
    t = s.strip().strip("\\'\"|`~_")
    if re.fullmatch(r"[(\-△]?[\d,. ]+[)]?", t) and re.search(r"\d[.,] ?\d{3}", t):
        t = t.replace(" ", "")
    if re.fullmatch(r"[(\-△]?\d{1,3}([.,]\d{3})+[)]?", t):
        return t.replace(".", ",")
    return s


def faint_mask(gray):
    from PIL import Image, ImageFilter
    W, H = gray.size
    small = gray.resize((max(1, W // 8), max(1, H // 8)), Image.Resampling.BOX)
    bg = np.asarray(small.filter(ImageFilter.MaxFilter(9)).resize(gray.size, Image.Resampling.BILINEAR), float)
    return np.asarray(gray, float) / np.maximum(bg, 1) < 0.85


def faint_rule_rows(nd, fixed_rows):
    H, W = nd.shape
    thin = nd & ~np.roll(nd, 4, axis=0) & ~np.roll(nd, -4, axis=0)
    out = []
    for y in merge_close(runs(thin.sum(axis=1) > W * 0.2), 8):
        if any(abs(y - x) <= 12 for x in fixed_rows):
            continue
        row = thin[max(0, y - 2):y + 3].any(axis=0)
        best = cur = 0
        for v in row:
            cur = cur + 1 if v else 0
            best = max(best, cur)
        if best > W * 0.1:
            out.append(y)
    return out


def ocr_tables(pil, lang):
    pil, angle = deskew(pil)
    g = np.asarray(pil.convert("L"))
    dark = g < 150
    H, W = dark.shape
    hs = merge_close(runs(dark.sum(axis=1) > W * 0.2), 8)
    # Light-gray rules are brighter than 150. Only on a page where the fixed threshold finds no grid, look for
    # thin rules that are dark relative to the local background (#16); other pages keep their exact output.
    faint = faint_mask(pil.convert("L")) if len(hs) < 2 else None
    if faint is not None:
        hs = sorted(hs + faint_rule_rows(faint, hs))
    if len(hs) < 2:
        return []
    groups, cur = [], [hs[0]]
    for y in hs[1:]:
        if y - cur[-1] > H * 0.15:
            groups.append(cur)
            cur = [y]
        else:
            cur.append(y)
    groups.append(cur)
    allw = [w for w in ocr_words(pil, lang) if w["bottom"] - w["top"] < H * 0.05]
    tables = []
    for ys in groups:
        if len(ys) < 2 or ys[-1] - ys[0] < 40:
            continue
        y0, y1 = ys[0], ys[-1]
        row_dark = dark[ys[0]]
        xl, xr = int(np.argmax(row_dark)), int(W - np.argmax(row_dark[::-1]))
        words = [w for w in allw if y0 <= (w["top"] + w["bottom"]) / 2 <= y1 and xl - 5 <= (w["x0"] + w["x1"]) / 2 <= xr + 5]
        if not words:
            continue
        band = dark[y0:y1 + 1, xl:xr]
        vx = [xl + x for x in merge_close(runs(band.sum(axis=0) > (y1 - y0) * 0.6), 10)]
        if faint is not None:
            fb = faint[y0:y1 + 1, xl:xr]
            fb = fb & ~np.roll(fb, 4, axis=1) & ~np.roll(fb, -4, axis=1)
            vx += [xl + x for x in merge_close(runs(fb.sum(axis=0) > (y1 - y0) * 0.6), 10) if all(abs(xl + x - v) > 12 for v in vx)]
        xs = sorted(set([xl] + vx + [xr]))
        xs = merge_close(xs, 15)
        if len(xs) < 4:
            xs = gap_columns(words, xl, xr, max(18, int(W * 0.012)))
        rows = merge_close(sorted(set(ys)), 8)
        lw = sorted(words, key=lambda w: (w["top"] + w["bottom"]) / 2)
        pseudo = line_bands(lw, rows, tol=max(8, int(np.median([w["bottom"] - w["top"] for w in lw]) * 0.6)))
        rows = [y for b in pseudo for y in b[:-1]] + [rows[-1]]
        nr, nc = len(rows) - 1, len(xs) - 1
        grid = [[[] for _ in range(nc)] for _ in range(nr)]
        for w in words:
            cx, cy = (w["x0"] + w["x1"]) / 2, (w["top"] + w["bottom"]) / 2
            r = next((i for i in range(nr) if rows[i] <= cy < rows[i + 1]), nr - 1)
            c = next((i for i in range(nc) if xs[i] <= cx < xs[i + 1]), nc - 1)
            grid[r][c].append((w["x0"], w["text"]))
        grid = [[fix_ocr_number(" ".join(t for _, t in sorted(c))) for c in row] for row in grid]
        grid, merges = prune(grid, [])
        if len(grid) >= 2:
            tables.append({"grid": grid, "merges": merges, "bbox": (xl, y0, xr, y1), "src_words": [fix_ocr_number(w["text"]) for w in words], "mode": f"ocr({angle:+.1f}°)"})
    return tables


THIN = Side(style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD = PatternFill("solid", fgColor="E8EEF7")


YEAR_RE = re.compile(r"(19|20)\d{2}(\.\d{1,2})?")


def first_row_is_data(row):
    """A table box that continues a header box above it starts with a data row (e.g. 'C. 제조업 537,580 504,728').

    Year-only rows (2023, 2025.5) stay headers.
    """
    filled = [clean(v) for v in row if v and clean(v)]
    nums = [v for v in filled if parse_number(v)]
    return len(nums) >= 2 and len(nums) * 2 > len(filled) and not all(YEAR_RE.fullmatch(v) for v in nums)


def write_table(ws, t, top=1):
    nums, colsum = [], {}
    head = None if first_row_is_data(t["grid"][0]) else top
    for r, row in enumerate(t["grid"], start=top):
        for c, val in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c)
            p = parse_number(val) if r != head else None
            if p:
                cell.value = p[0]
                cell.number_format = "0.0%" if p[1] else ("#,##0" if isinstance(p[0], int) else "#,##0.##")
                if not p[1]:
                    nums.append(p[0])
                    colsum[c] = colsum.get(c, 0) + p[0]
            else:
                # Some PDFs put \x01 between words; Excel cannot store control characters.
                cell.value = CONTROL_RE.sub(" ", val) if val else None
            cell.border = BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            if r == head:
                cell.font = Font(bold=True)
                cell.fill = HEAD
    for r0, c0, r1, c1 in t["merges"]:
        ws.merge_cells(start_row=r0 + top, start_column=c0 + 1, end_row=r1 + top, end_column=c1 + 1)
    for c in range(1, len(t["grid"][0]) + 1):
        width = max((len(str(row[c - 1] or "")) for row in t["grid"]), default=8)
        letter = get_column_letter(c)
        ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0, min(max(8, width * 1.6), 60))
    if top == 1:
        ws.freeze_panes = "A2"
    return nums, colsum


def looks_like_title_box(grid, nums):
    """A tiny table with no numeric cells is usually a boxed title (e.g. a statement header), not data."""
    return not nums and len(grid) <= 4 and len(grid[0]) <= 3


def parse_pages(spec, n):
    if not spec:
        return list(range(n))
    out = []
    for part in spec.split(","):
        a, _, b = part.partition("-")
        out += list(range(int(a) - 1, int(b or a)))
    return [p for p in out if 0 <= p < n]


LABELS = {
    "ko": {
        "checksum": "검산",
        "headers": (
            "표", "페이지", "방식", "행 수", "열 수", "숫자 셀 수", "숫자 셀 합계",
            "표 숫자 토큰 수", "표 숫자 토큰 합계", "원문 숫자 수", "원문 숫자 합계",
            "일치", "열별 합계", "참고",
        ),
        "needs_review": "확인 필요",
        "title_box": "제목 상자일 수 있음",
        "tables": "표",
        "stacked_title": "{name} ({page}쪽)",
    },
    "en": {
        "checksum": "Checksum",
        "headers": (
            "Table", "Page", "Method", "Rows", "Columns", "Numeric cells",
            "Numeric cell sum", "Numeric tokens", "Numeric token sum", "Source numbers",
            "Source sum", "Match", "Column totals", "Note",
        ),
        "needs_review": "Needs review",
        "title_box": "Possible title box",
        "tables": "Tables",
        "stacked_title": "{name} (page {page})",
    },
}


def main():
    ap = argparse.ArgumentParser(prog="pdf2xlsx", description="PDF tables to Excel with a checksum sheet (검산).")
    ap.add_argument("pdf", help="input PDF")
    ap.add_argument("xlsx", help="output .xlsx")
    ap.add_argument("--ocr", choices=["auto", "force", "off"], default="auto", help="auto: OCR only pages without text (default)")
    ap.add_argument("--pages", help="pages to convert, e.g. 1-3,7 (default: all)")
    ap.add_argument("--dpi", type=int, default=300, help="render resolution for OCR (default: 300)")
    ap.add_argument("--lang", default="kor+eng", help="OCR language (default: kor+eng)")
    ap.add_argument("--labels", choices=LABELS, default="ko", help="workbook label language (default: ko); does not change OCR")
    ap.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    ap.add_argument("--unruled", action="store_true", help="on text pages with no ruled table, look for statement-style tables (one rule under the header, no cell lines)")
    ap.add_argument("--single-sheet", action="store_true", help="stack every table into one sheet instead of one sheet per table")
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    a = ap.parse_args()
    labels = LABELS[a.labels]

    found = []
    try:
        with pdfplumber.open(a.pdf) as pdf:
            doc = pdfium.PdfDocument(a.pdf)
            for pi in parse_pages(a.pages, len(pdf.pages)):
                page = pdf.pages[pi]
                has_text = len((page.extract_text() or "").strip()) >= 30
                if a.ocr == "off" and not has_text:
                    print(
                        f"pdf2xlsx: page {pi + 1} appears to be scanned (no text layer); "
                        "try --ocr auto or --ocr force.",
                        file=sys.stderr,
                    )
                if a.ocr == "force" or (a.ocr == "auto" and not has_text):
                    pil = doc[pi].render(scale=a.dpi / 72).to_pil()
                    ts = ocr_tables(pil, a.lang)
                else:
                    ts = text_tables(page)
                    if not ts and a.unruled:
                        ts = unruled_tables(page)
                        prev = found[-1] if found else None
                        if not ts and prev and prev["mode"] == "unruled" and prev["page"] == pi:
                            ts = unruled_continuation(page, prev)
                for t in ts:
                    t["page"] = pi + 1
                    found.append(t)
    except pdfplumber.utils.exceptions.PdfminerException as exc:
        message = str(exc).lower()
        if "password" in message or "encrypt" in message:
            detail = "the PDF is password-protected; remove the password and try again"
        else:
            detail = "the file is empty, damaged, or is not a valid PDF; check the input file"
        print(f"pdf2xlsx: cannot read input PDF: {detail}.", file=sys.stderr)
        return 2
    except ImportError:
        print("pdf2xlsx: this PDF has scanned pages, and no OCR engine is installed; install ocrmac (macOS) "
              "or pytesseract with tesseract, use --ocr off to skip them, or try the browser demo's OCR beta.",
              file=sys.stderr)
        return 2

    wb = Workbook()
    chk = wb.active
    chk.title = labels["checksum"]
    chk.append(labels["headers"])
    for c in chk[1]:
        c.font = Font(bold=True)
        c.fill = HEAD
    allok = 0
    stacked = wb.create_sheet(labels["tables"]) if a.single_sheet else None
    next_row = 1
    for i, t in enumerate(found, start=1):
        name = f"T{i:02d}_p{t['page']}"
        if stacked is None:
            ws = wb.create_sheet(name)
            nums, colsum = write_table(ws, t)
        else:
            ws = stacked
            title = labels["stacked_title"].format(name=name, page=t["page"])
            ws.cell(row=next_row, column=1, value=title).font = Font(bold=True, color="217346")
            nums, colsum = write_table(ws, t, top=next_row + 1)
            next_row += len(t["grid"]) + 3
        src_vals = numeric_tokens(t["src_words"])
        grid_vals = numeric_tokens(" ".join(v or "" for row in t["grid"] for v in row).split())
        ok = Counter(grid_vals) == Counter(src_vals)
        allok += ok
        note = labels["title_box"] if looks_like_title_box(t["grid"], nums) else ""
        chk.append([
            name, t["page"], t["mode"], len(t["grid"]), len(t["grid"][0]), len(nums), round(sum(nums), 6),
            len(grid_vals), round(sum(grid_vals), 6), len(src_vals), round(sum(src_vals), 6), "OK" if ok else labels["needs_review"],
            "; ".join(f"{get_column_letter(c)}={round(v, 6):,}" for c, v in sorted(colsum.items())),
            note,
        ])
    for col, w in zip("ABCDEFGHIJKLMN", [12, 7, 6, 6, 6, 9, 16, 9, 16, 9, 16, 9, 60, 18]):
        chk.column_dimensions[col].width = w
    wb.save(a.xlsx)
    print(f"tables={len(found)} check_ok={allok}/{len(found)} -> {a.xlsx}")


if __name__ == "__main__":
    sys.exit(main())
