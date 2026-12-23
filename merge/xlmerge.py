#!/usr/bin/env python3
"""xlmerge-checksum: 여러 엑셀·CSV 파일을 한 통합 문서로 합치고 검산 시트를 붙인다.

사용법:
  xlmerge OUT.xlsx IN1.csv IN2.xlsx 폴더/ ... [--rules rules.json] [--dedupe-on 열1,열2] [--no-dedupe] [--lang ko|en]

- CSV 인코딩(UTF-8, CP949, BOM이 있는 UTF-16)과 구분자(쉼표, 탭, 세미콜론, 세로줄)를 파일마다 알아낸다.
- rules.json의 columns로 서로 다른 열 이름을 한 이름으로 맞춘다.
- 같은 행(기본: 모든 열 값이 같음)은 처음 나온 것만 남기고 '중복' 시트로 옮긴다.
- '검산' 시트: 원본별 읽은 행·중복 제거 행·남은 행, 숫자 열마다 원본 합계·중복 합계·취합 합계,
  그리고 저장할 취합 시트를 다시 읽어 센 값과 맞는지(OK/불일치)를 적는다.
"""
import argparse
import codecs
import csv
import datetime as dt
import fnmatch
import io
import itertools
import json
import re
import sys
import unicodedata
from collections import OrderedDict
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

__version__ = "0.1.11"

ENCODINGS = (("utf-8-sig", "utf-8"), ("cp949", "cp949"))
DELIMITERS = (",", "\t", ";", "|")
CSV_SUFFIXES = (".csv", ".tsv", ".txt")
XLSX_SUFFIXES = (".xlsx", ".xlsm")
RULE_KEYS = {"columns", "types", "required", "dedupe_on", "sum", "group_by"}

BOLD = Font(bold=True)
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")
ERR_FILL = PatternFill("solid", fgColor="FFE0E0")
BAD_FILL = PatternFill("solid", fgColor="FF9999")
OK_FILL = PatternFill("solid", fgColor="D9F2D9")

SRC_COL, LINE_COL, NOTE_COL = "원본 파일", "원본 행", "확인 필요"

LABELS = {
    "ko": {
        "merged": "취합", "checksum": "검산", "duplicates": "중복", "summary": "요약_",
        "source": (SRC_COL, LINE_COL), "note": NOTE_COL, "kept": ("남긴 행의 원본", "남긴 행 번호"),
        "count": "건수", "total": "합계", "rows": "행 수", "column_total": "{} 합계",
        "headers": ("원본", "인코딩", "읽은 행", "중복 제거 행", "취합 행", "확인 필요 행"),
        "totals": ("원본 합계", "중복 합계", "취합 합계"),
        "checks": ("검산 항목", "원본 - 중복", "취합 시트에서 다시 센 값", "결과"),
        "mismatch": "불일치", "key": "중복 기준", "no_dedupe": "중복 제거 안 함", "unmapped": "매핑 안 된 열",
        "bad_number": "숫자 아님", "bad_date": "날짜 아님", "missing": "빈 값",
        "title_rows": "제목 줄 건너뜀", "total_row": "합계 행일 수 있음: {!r} (합치면 숫자가 두 번 더해집니다)",
        "extra_cells": "머리글보다 칸이 많아 뒤 칸을 취합하지 못함: {}",
        "dup_value": "{} 열 이름이 겹쳐 다른 값을 취합하지 못함: {!r}",
        "dropped": "합계로 확인할 수 없는 칸", "dropped_text": "{} 열 (숫자로 읽지 못해 글자로 둠)",
        "dropped_unmapped": "{} 매핑 안 된 열 {}", "dropped_extra": "{} 머리글 밖 칸", "dropped_dup": "{} 이름이 겹친 {} 열",
        "dropped_formula": "{} 저장된 계산값이 없는 수식 (엑셀에서 열어 저장하면 읽힘)",
        "dropped_percent": "{} 열: '%' 글자와 % 없는 숫자가 섞여 합계의 단위가 다름",
        "percent_mix": "{} 단위 확인: '%' 글자와 % 없는 숫자가 같은 열에 있음",
        "skipped": "폴더에서 읽지 않은 파일 (하위 폴더, .xls 등)",
    },
    "en": {
        "merged": "Merged", "checksum": "Checksum", "duplicates": "Duplicates", "summary": "Summary_",
        "source": ("Source file", "Source row"), "note": "Needs check", "kept": ("Kept source file", "Kept source row"),
        "count": "Count", "total": "Total", "rows": "Row count", "column_total": "{} total",
        "headers": ("Source", "Encoding", "Rows read", "Duplicates removed", "Rows kept", "Rows to check"),
        "totals": ("source total", "duplicate total", "merged total"),
        "checks": ("Check", "Source - duplicates", "Recounted from Merged", "Result"),
        "mismatch": "Needs check", "key": "Duplicate key", "no_dedupe": "Deduplication disabled",
        "unmapped": "Unmapped columns",
        "bad_number": "not a number", "bad_date": "not a date", "missing": "missing value",
        "title_rows": "Title rows skipped", "total_row": "Possible total row: {!r} (merging would count it twice)",
        "extra_cells": "More cells than headers; trailing cells not merged: {}",
        "dup_value": "Column name repeated; a different value was not merged for {}: {!r}",
        "dropped": "Cells the totals cannot account for", "dropped_text": "column {} (not read as numbers, kept as text)",
        "dropped_unmapped": "{} unmapped column {}", "dropped_extra": "{} cells beyond the header",
        "dropped_dup": "{} repeated column {}",
        "dropped_formula": "{} formulas without a saved value (open and save in Excel)",
        "dropped_percent": "column {}: '%' text mixed with plain numbers, so the total mixes units",
        "percent_mix": "{} unit check: '%' text and plain numbers in the same column",
        "skipped": "Files in the folder not read (subfolders, .xls etc.)",
    },
}


MESSAGES = {
    "ko": {
        "encoding": "{}: 글자 인코딩을 읽지 못했습니다 (UTF-8, CP949, BOM이 있는 UTF-16만 지원)",
        "missing": "{}: 파일이 없습니다",
        "excel": "{}: 엑셀 파일로 열지 못했습니다 ({})",
        "format": "{}: 지원하지 않는 형식입니다 (.csv .tsv .txt .xlsx .xlsm)",
        "no_files": "합칠 파일이 없습니다",
        "json": "규칙 파일이 올바른 JSON이 아닙니다: {}",
        "object": "규칙은 JSON 객체여야 합니다",
        "unknown": "규칙에 모르는 키가 있습니다: {}",
        "type": "types.{}: number, date, text 중 하나여야 합니다",
        "empty": "읽을 행이 없습니다. 빈 파일이거나 머리글 줄만 있습니다: {}",
        "sum": "sum에 적은 열이 없습니다: {}",
        "dedupe": "중복 기준 열이 없습니다: {}",
        "group": "group_by 열이 없습니다: {}",
        "output": "OUT은 .xlsx 파일이어야 합니다",
        "error": "오류",
    },
    "en": {
        "encoding": "{}: unsupported encoding (expected UTF-8, CP949 or UTF-16 with BOM)",
        "missing": "{}: file not found",
        "excel": "{}: could not open Excel file ({})",
        "format": "{}: unsupported file format (.csv .tsv .txt .xlsx .xlsm)",
        "no_files": "No files to merge",
        "json": "Invalid JSON in rules file: {}",
        "object": "Rules must be a JSON object",
        "unknown": "Unknown rule keys: {}",
        "type": "types.{}: expected number, date or text",
        "empty": "No rows to read. Files are empty or contain only headers: {}",
        "sum": "Missing columns for sum: {}",
        "dedupe": "Missing deduplication columns: {}",
        "group": "Missing columns for group_by: {}",
        "output": "OUT must be an .xlsx file",
        "error": "error",
    },
}


class InputError(Exception):
    pass


_AMOUNT = r"[-△▲+]?(\d{1,3}(,\d{3})+|\d{1,3}( \d{3})+|\d+)?(\.\d+)?"
NUM_RE = re.compile(rf"^(\({_AMOUNT}\)|{_AMOUNT})(원|개|명|건|%)?$")


def to_number(v, lang="ko"):
    if v is None or v == "":
        return None, None
    if isinstance(v, bool):
        return None, f"{LABELS[lang]['bad_number']}: {v!r}"
    if isinstance(v, (int, float)):
        return v, None
    # NFKC turns full-width digits/commas/minus and no-break spaces into their ASCII forms.
    s = re.sub(r"\s*([()\-△▲+원개명건%])\s*", r"\1", unicodedata.normalize("NFKC", str(v)).strip())
    if not s or not any(ch.isdigit() for ch in s) or not NUM_RE.match(s):
        return None, f"{LABELS[lang]['bad_number']}: {v!r}"
    neg = s.startswith(("(", "-", "△", "▲"))
    d = Decimal(re.sub(r"[()\-△▲+,원개명건% ]", "", s))
    d = -d if neg else d
    return (int(d) if d == d.to_integral_value() else float(d)), None


def looks_numeric(v):
    """A cell a reader would take for an amount, including forms xlmerge does not convert
    ('$1,200', '−500' with U+2212, SAP's trailing minus '1,200-'). Used only to report numbers left out of totals."""
    if _is_num(v):
        return True
    if not isinstance(v, str):
        return False
    s = re.sub(r"^[$₩€¥£]\s*|\s*[$₩€¥£]$", "", v.strip().replace("\u2212", "-"))
    if len(s) > 1 and s.endswith("-"):
        s = "-" + s[:-1]
    n, err = to_number(s)
    return err is None and n is not None


DASHES = {"-", "–", "—", "－"}


def is_dash(v):
    """A lone dash is how Korean public data writes "none"; it should not turn a number column into text."""
    return isinstance(v, str) and v.strip() in DASHES


# A per-file total row (합계/소계/총계/계/Total) counts its numbers twice once files are stacked.
TOTAL_RE = re.compile(r"^\s*(합\s*계|소\s*계|총\s*계|총\s*합\s*계|계|total|sub\s*total|grand\s*total)\s*:?\s*$", re.I)


def looks_like_code(v):
    return isinstance(v, str) and len(v.strip()) > 1 and v.strip()[0] == "0" and v.strip()[1].isdigit()


DATE_FORMATS = ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d", "%Y%m%d", "%y-%m-%d", "%y.%m.%d",
                "%m/%d/%Y", "%Y-%m-%d %H:%M:%S", "%Y.%m.%d %H:%M")


def to_date(v, lang="ko"):
    if v is None or v == "":
        return None, None
    if isinstance(v, dt.datetime):
        return v.date(), None
    if isinstance(v, dt.date):
        return v, None
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 80000:  # 엑셀 일련번호
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v)), None
    s = re.sub(r"\s*\(.\)$", "", str(v).strip()).rstrip(".")
    s = re.sub(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일", r"\1-\2-\3", s)
    for f in DATE_FORMATS:
        try:
            return dt.datetime.strptime(s, f).date(), None
        except ValueError:
            pass
    return None, f"{LABELS[lang]['bad_date']}: {v!r}"


def norm_key(s):
    return re.sub(r"[\s_\-()/.]", "", str(s or "")).lower()


def is_blank(row):
    return all(v is None or (isinstance(v, str) and v.strip() == "") for v in row)


def decode(raw, name, *, lang="ko"):
    encodings = ENCODINGS
    # The UTF-32 LE BOM starts with the same two bytes as the UTF-16 LE BOM.
    if raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)) and not raw.startswith(codecs.BOM_UTF32_LE):
        encodings = (("utf-16", "utf-16"),)
    for enc, label in encodings:
        try:
            return raw.decode(enc), label
        except UnicodeDecodeError:
            continue
    raise InputError(MESSAGES[lang]["encoding"].format(name))


def sniff_delimiter(line):
    counts = {d: line.count(d) for d in DELIMITERS}
    best = max(counts, key=counts.get)
    return best if counts[best] else ","


def clean_header(header):
    out = []
    for i, h in enumerate(header, start=1):
        h = "" if h is None else str(h).strip()
        out.append(h or f"열{i}")
    return out


TITLE_SCAN_ROWS = 5


def _filled(row):
    return sum(v is not None and str(v).strip() != "" for v in row)


def _text_rows(text, delimiter):
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    start = 1
    for row in reader:
        line, start = start, reader.line_num + 1
        if not is_blank(row):
            yield line, row


def _header_index(rows):
    # Limit the heuristic to a short prefix; never discard a multi-cell row.
    for i, (_, row) in enumerate(rows[:TITLE_SCAN_ROWS]):
        if _filled(row) >= 2:
            return i
    return 0


def _text_layout(text):
    first = next((ln for ln in text.splitlines() if ln.strip()), "")
    fallback = sniff_delimiter(first)
    options = []
    for delim in dict.fromkeys((fallback, *DELIMITERS)):
        sample = list(itertools.islice(_text_rows(text, delim), TITLE_SCAN_ROWS + 1))
        if sample and _filled(sample[0][1]) >= 2 and delim == fallback:
            # Preserve ordinary files' delimiter selection.
            return delim, 0
        idx = _header_index(sample)
        # Require a following record of the same width before skipping a title.
        if idx and idx + 1 < len(sample) and len(sample[idx][1]) == len(sample[idx + 1][1]):
            options.append((delim, idx))
    return options[0] if len(options) == 1 else (fallback, 0)


def _merged_header(ws, rows, idx):
    """A header cell merged across columns ('매출' over '1분기', '2분기') is a group label:
    join it with the row below instead of reading that row as data."""
    line, header = rows[idx]
    spans = [m for m in ws.merged_cells.ranges if m.min_row == line and m.max_col > m.min_col]
    below = rows[idx + 1][1] if idx + 1 < len(rows) and rows[idx + 1][0] == line + 1 else []
    grouped = {c for m in spans for c in range(m.min_col, m.max_col + 1)}
    # In a real second header row the columns outside the groups are empty (or merged from above);
    # a value there ('금액' 1000 under a merged '품목') means the row is data (#26).
    if not spans or not all(c <= len(below) and below[c - 1] not in (None, "") for c in grouped) or any(
            v not in (None, "") for c, v in enumerate(below, 1) if c not in grouped):
        return header, rows[idx + 1:]
    header = list(header)
    for m in spans:
        for c in range(m.min_col + 1, m.max_col + 1):
            header[c - 1] = header[m.min_col - 1]
    joined = [" ".join(str(x).strip() for x in pair if x is not None and str(x).strip())
              for pair in zip(header, rows[idx + 1][1])]
    return joined, rows[idx + 2:]


def _uncached_formulas(p, ws):
    """Formula cells with no saved result read as empty with data_only=True (files written by scripts)."""
    fwb = load_workbook(p, read_only=True)
    n = sum(v is None and isinstance(f, str) and f.startswith("=")
            for vals, formulas in zip(ws.iter_rows(values_only=True), fwb[ws.title].iter_rows(values_only=True))
            for v, f in zip(vals, formulas))
    fwb.close()
    return n


def read_file(path, *, title_rows=None, uncached=None, lang="ko"):
    p = Path(path)
    suffix = p.suffix.lower()
    if not p.is_file():
        raise InputError(MESSAGES[lang]["missing"].format(p))
    if suffix in XLSX_SUFFIXES:
        try:
            wb = load_workbook(p, data_only=True)  # read-only mode does not expose merged cells
        except Exception as e:  # openpyxl raises many unrelated exception types on corrupt files
            raise InputError(MESSAGES[lang]["excel"].format(p.name, type(e).__name__)) from e
        sources = []
        for ws in wb.worksheets:
            rows = [(i, list(r)) for i, r in enumerate(ws.iter_rows(values_only=True), start=1) if r and not is_blank(r)]
            if rows:
                idx = _header_index(rows)
                name = f"{p.name}:{ws.title}"
                if idx and title_rows is not None:
                    title_rows[name] = [line for line, _ in rows[:idx]]
                if uncached is not None:
                    uncached[name] = _uncached_formulas(p, ws)
                header, body = _merged_header(ws, rows, idx)
                sources.append((name, "xlsx", clean_header(header), body))
        wb.close()
        return sources
    if suffix not in CSV_SUFFIXES:
        raise InputError(MESSAGES[lang]["format"].format(p.name))
    text, enc = decode(p.read_bytes(), p.name, lang=lang)
    delim, idx = _text_layout(text)
    rows = _text_rows(text, delim)
    skipped = [line for line, _ in itertools.islice(rows, idx)]
    header = next(rows, None)
    if skipped and title_rows is not None:
        title_rows[p.name] = skipped
    return [(p.name, enc, clean_header(header[1]), list(rows))] if header else []


# Spreadsheets this tool cannot open; inside a dropped folder they must not vanish without a word.
UNREAD_SUFFIXES = (".xls", ".xlsb", ".ods", ".numbers")


def expand_inputs(inputs, out, *, lang="ko", skipped=None):
    files = []
    out_resolved = Path(out).resolve()
    for item in inputs:
        p = Path(item)
        if p.is_dir():
            kids = sorted(k for k in p.iterdir() if k.suffix.lower() in CSV_SUFFIXES + XLSX_SUFFIXES
                          and not k.name.startswith(("~$", ".")))
            files.extend(k for k in kids if k.resolve() != out_resolved)
            if skipped is not None:
                # Subfolders are not read; any spreadsheet under them, or an unsupported one here, is reported.
                skipped.extend(str(k.relative_to(p)) for k in sorted(p.rglob("*"))
                               if k.is_file() and not any(part.startswith(("~$", ".")) for part in k.relative_to(p).parts)
                               and (k.suffix.lower() in UNREAD_SUFFIXES or (k.parent != p and k.suffix.lower() in CSV_SUFFIXES + XLSX_SUFFIXES)))
        else:
            files.append(p)
    if not files:
        raise InputError(MESSAGES[lang]["no_files"])
    return files


def load_rules(rules, *, lang="ko"):
    if rules is None:
        return {}
    if isinstance(rules, (str, Path)):
        try:
            rules = json.loads(Path(rules).read_text(encoding="utf-8-sig"))
        except FileNotFoundError as e:
            raise InputError(MESSAGES[lang]["missing"].format(rules)) from e
        except json.JSONDecodeError as e:
            raise InputError(MESSAGES[lang]["json"].format(e)) from e
    if not isinstance(rules, dict):
        raise InputError(MESSAGES[lang]["object"])
    unknown = set(rules) - RULE_KEYS
    if unknown:
        raise InputError(MESSAGES[lang]["unknown"].format(', '.join(sorted(unknown))))
    for k, v in rules.get("types", {}).items():
        if v not in ("number", "date", "text"):
            raise InputError(MESSAGES[lang]["type"].format(k))
    return rules


def merge(inputs, out, rules=None, dedupe_on=None, dedupe=True, lang="ko"):
    if lang not in LABELS:
        raise InputError(f"Unsupported workbook language: {lang}")
    labels = LABELS[lang]
    rules = load_rules(rules, lang=lang)
    skipped = []
    files = expand_inputs(inputs, out, lang=lang, skipped=skipped)

    alias, patterns, columns = {}, [], []
    for canon, aliases in rules.get("columns", {}).items():
        columns.append(canon)
        for a in [canon, *aliases]:
            if "*" in a:
                patterns.append((norm_key(a), canon))
            else:
                alias[norm_key(a)] = canon
    fixed_columns = bool(columns)

    sources, records, unmapped, empty = OrderedDict(), [], OrderedDict(), []
    dropped = OrderedDict()  # where -> count of input cells (numbers, formulas) that cannot reach any total
    for f in files:
        title_rows, uncached = {}, {}
        tables = read_file(f, title_rows=title_rows, uncached=uncached, lang=lang)
        for name, n in uncached.items():
            if n:
                dropped[labels["dropped_formula"].format(name)] = n
        if not tables:
            empty.append(Path(f).name)
        for name, enc, header, body in tables:
            sources[name] = {"encoding": enc, "rows": 0, "title_rows": title_rows.get(name, [])}
            if not body:
                # A header-only file (or a note in a dropped folder) adds no rows, so it must not add columns.
                continue
            mapping = []
            for h in header:
                canon = alias.get(norm_key(h)) or next(
                    (c for p, c in patterns if fnmatch.fnmatchcase(norm_key(h), p)), None)
                if canon is None and not fixed_columns:
                    canon = h
                    alias[norm_key(h)] = h
                    columns.append(h)
                if canon is None:
                    unmapped.setdefault(name, []).append(h)
                mapping.append(canon)
            for line, row in body:
                rec, notes = {}, []
                for h, canon, v in zip(header, mapping, row):
                    if canon is None:
                        if looks_numeric(v):
                            _count(dropped, labels["dropped_unmapped"].format(name, h))
                        continue
                    v = v.strip() if isinstance(v, str) else v
                    if rec.get(canon) in (None, ""):
                        rec[canon] = v
                    elif v not in (None, "") and v != rec[canon]:
                        notes.append(labels["dup_value"].format(canon, v))
                        if looks_numeric(v):
                            _count(dropped, labels["dropped_dup"].format(name, canon))
                extra = [str(v).strip() for v in row[len(mapping):] if v is not None and str(v).strip()]
                if extra:
                    notes.append(labels["extra_cells"].format(", ".join(extra)))
                    for v in extra:
                        if looks_numeric(v):
                            _count(dropped, labels["dropped_extra"].format(name))
                records.append({"src": name, "line": line, "values": rec, "notes": notes})
                sources[name]["rows"] += 1

    if not records:
        raise InputError(MESSAGES[lang]["empty"].format(', '.join(empty) or ', '.join(sources)))

    types = dict(rules.get("types", {}))
    for c in columns:
        if c in types:
            continue
        vals = [r["values"].get(c) for r in records
                if r["values"].get(c) not in (None, "") and not is_dash(r["values"].get(c))]
        # A mostly-numeric column keeps its sum; cells with digits that do not parse ('1,234 567', '[1,234]') are
        # flagged below instead of silently turning the whole column into text.
        bad = [v for v in vals if to_number(v)[1] is not None]
        if vals and not any(looks_like_code(v) for v in vals) and (
                not bad or (len(bad) < len(vals) / 2 and all(any(ch.isdigit() for ch in str(v)) for v in bad))):
            types[c] = "number"
    for c in columns:
        # A column that reads like amounts but stayed text ('N/A' in one cell, '$1,200', '−500') has no total at all.
        if types.get(c) in ("number", "date") or c in rules.get("types", {}):
            continue
        vals = [r["values"].get(c) for r in records
                if r["values"].get(c) not in (None, "") and not is_dash(r["values"].get(c))]
        n = sum(looks_numeric(v) for v in vals)
        if n and n >= len(vals) / 2 and not any(looks_like_code(v) for v in vals):
            dropped[labels["dropped_text"].format(c)] = n
    missing = [c for c in (rules.get("sum") or []) if c not in columns]
    if missing:
        raise InputError(MESSAGES[lang]["sum"].format(', '.join(missing)))
    sums = list(rules["sum"]) if rules.get("sum") else [c for c in columns if types.get(c) == "number"]
    required = rules.get("required", [])

    # '12%' becomes 12 while a percent cell (shown 50%) is 0.5 and a plain 50 is 50: their sum means nothing.
    percent_mix = set()
    for c in columns:
        if types.get(c) != "number":
            continue
        vals = [r["values"].get(c) for r in records if r["values"].get(c) not in (None, "") and not is_dash(r["values"].get(c))]
        pct = sum(isinstance(v, str) and v.strip().endswith("%") for v in vals)
        if 0 < pct < len(vals):
            percent_mix.add(c)
            dropped[labels["dropped_percent"].format(c)] = pct

    for r in records:
        vals = r["values"]
        label = next((v for v in vals.values() if isinstance(v, str) and v.strip()), "")
        if TOTAL_RE.match(label) and any(types.get(c) == "number" and vals.get(c) not in (None, "") for c in columns):
            r["notes"].append(labels["total_row"].format(label.strip()))
        for c in columns:
            t = types.get(c)
            if t not in ("number", "date") or is_dash(vals.get(c)):
                continue
            conv, err = (to_number if t == "number" else to_date)(vals.get(c), lang)
            if err:
                r["notes"].append(f"{c} {err}")
            else:
                if t == "number" and c in percent_mix and str(vals.get(c)).strip().endswith("%"):
                    r["notes"].append(labels["percent_mix"].format(c))
                vals[c] = conv
        for c in required:
            if vals.get(c) in (None, ""):
                r["notes"].append(f"{c} {labels['missing']}")

    key_cols = dedupe_on or rules.get("dedupe_on") or columns
    bad_keys = [c for c in key_cols if c not in columns]
    if bad_keys:
        raise InputError(MESSAGES[lang]["dedupe"].format(', '.join(bad_keys)))
    seen, kept, dups = {}, [], []
    for r in records:
        key = tuple(_key(r["values"].get(c)) for c in key_cols)
        if dedupe and key in seen:
            r["first"] = seen[key]
            dups.append(r)
        else:
            seen.setdefault(key, r)
            kept.append(r)

    wb = Workbook()
    ws = wb.active
    ws.title = labels["merged"]
    _write_table(ws, columns + [*labels["source"], labels["note"]],
                 ([r["values"].get(c) for c in columns] + [r["src"], r["line"], "; ".join(r["notes"])] for r in kept))
    for i, r in enumerate(kept, start=2):
        if r["notes"]:
            for cell in ws[i]:
                cell.fill = ERR_FILL
    _formats(ws, columns, types)

    report = _checksum_sheet(wb, ws, columns, sums, sources, records, kept, dups, unmapped, key_cols, dedupe, labels,
                             dropped, skipped)

    ds = wb.create_sheet(labels["duplicates"])
    _write_table(ds, columns + [*labels["source"], *labels["kept"]],
                 ([r["values"].get(c) for c in columns] + [r["src"], r["line"], r["first"]["src"], r["first"]["line"]]
                  for r in dups))
    _formats(ds, columns, types)

    for gb in rules.get("group_by", []):
        gb = [gb] if isinstance(gb, str) else list(gb)
        bad = [c for c in gb if c not in columns]
        if bad:
            raise InputError(MESSAGES[lang]["group"].format(', '.join(bad)))
        agg = OrderedDict()
        for r in sorted(kept, key=lambda r: tuple(str(r["values"].get(c) or "") for c in gb)):
            a = agg.setdefault(tuple(r["values"].get(c) for c in gb), {"n": 0, **{s: Decimal(0) for s in sums}})
            a["n"] += 1
            for s in sums:
                if _is_num(r["values"].get(s)):
                    a[s] += Decimal(str(r["values"][s]))
        gs = wb.create_sheet((labels["summary"] + "_".join(gb))[:31])
        _write_table(gs, gb + [labels["count"]] + sums,
                     (list(k) + [a["n"]] + [_plain(a[s]) for s in sums] for k, a in agg.items()))
        _formats(gs, gb, types)
        _number_cols(gs, range(len(gb) + 1, len(gb) + 2 + len(sums)))

    for sheet in wb.worksheets:
        _autowidth(sheet)
    wb.save(out)
    return report


def _count(d, k):
    d[k] = d.get(k, 0) + 1


def _key(v):
    if isinstance(v, str):
        return v.strip()
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def _is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _plain(d):
    return int(d) if d == d.to_integral_value() else float(d)


def _total(rows, col):
    return sum((Decimal(str(r["values"][col])) for r in rows if _is_num(r["values"].get(col))), Decimal(0))


def _checksum_sheet(wb, ws, columns, sums, sources, records, kept, dups, unmapped, key_cols, dedupe, labels, dropped,
                    skipped):
    cs = wb.create_sheet(labels["checksum"], 1)
    head = list(labels["headers"])
    for s in sums:
        head.extend(f"{s} {suffix}" for suffix in labels["totals"])
    per_source = []
    for name, info in sources.items():
        src_all = [r for r in records if r["src"] == name]
        src_dup = [r for r in dups if r["src"] == name]
        src_kept = [r for r in kept if r["src"] == name]
        row = [name, info["encoding"], len(src_all), len(src_dup), len(src_kept), sum(1 for r in src_kept if r["notes"])]
        for s in sums:
            row += [_plain(_total(src_all, s)), _plain(_total(src_dup, s)), _plain(_total(src_kept, s))]
        per_source.append(row)
    total_row = [labels["total"], "", len(records), len(dups), len(kept), sum(1 for r in kept if r["notes"])]
    for s in sums:
        total_row += [_plain(_total(records, s)), _plain(_total(dups, s)), _plain(_total(kept, s))]
    _write_table(cs, head, per_source + [total_row])
    for cell in cs[cs.max_row]:
        cell.font = BOLD
    _number_cols(cs, range(3, len(head) + 1))

    # 저장할 취합 시트를 다시 읽어 세어 본다: 원본 - 중복 = 취합 시트
    sheet_rows = list(ws.iter_rows(min_row=2, values_only=True))
    checks = [(labels["rows"], len(records) - len(dups), len(sheet_rows))]
    for s in sums:
        idx = columns.index(s)
        readback = sum((Decimal(str(v[idx])) for v in sheet_rows if _is_num(v[idx])), Decimal(0))
        checks.append((labels["column_total"].format(s), _plain(_total(records, s) - _total(dups, s)),
                       _plain(readback)))
    if dropped:
        # Input numbers that no total can contain: the sums above would agree with each other and still be short.
        checks.append((labels["dropped"], sum(dropped.values()), 0))
    if skipped:
        # Rows in files that were never opened cannot show up in any total above.
        checks.append((labels["skipped"], len(skipped), 0))
    cs.append([])
    start = cs.max_row + 1
    cs.append(labels["checks"])
    for c in cs[start]:
        c.font, c.fill = BOLD, HEAD_FILL
    results = []
    for label, expect, got in checks:
        ok = expect == got
        results.append({"item": label, "expected": expect, "sheet": got, "ok": ok})
        cs.append([label, expect, got, "OK" if ok else labels["mismatch"]])
        cs.cell(cs.max_row, 4).fill = OK_FILL if ok else BAD_FILL
        for col in (2, 3):
            cs.cell(cs.max_row, col).number_format = "#,##0.########"
    cs.append([])
    cs.append([labels["key"], ", ".join(key_cols) if dedupe else labels["no_dedupe"]])
    for name, info in sources.items():
        if info["title_rows"]:
            cs.append([labels["title_rows"], name, ", ".join(map(str, info["title_rows"]))])
    for name, hs in unmapped.items():
        cs.append([labels["unmapped"], name, ", ".join(hs)])
    for where, n in dropped.items():
        cs.append([labels["dropped"], where, n])
    for name in skipped:
        cs.append([labels["skipped"], name])
    cs.freeze_panes = "A2"

    return {
        "rows_in": len(records), "duplicates": len(dups), "rows_out": len(kept),
        "needs_check": sum(1 for r in kept if r["notes"]),
        "sources": [{"name": r[0], "encoding": r[1], "rows": r[2], "duplicates": r[3], "kept": r[4]} for r in per_source],
        "sums": {s: {"before": _plain(_total(records, s)), "duplicates": _plain(_total(dups, s)),
                     "after": _plain(_total(kept, s))} for s in sums},
        "checks": results, "check_ok": sum(r["ok"] for r in results), "check_total": len(results),
        "unmapped": {k: v for k, v in unmapped.items()},
        "dropped_numbers": dict(dropped),
        "skipped_files": list(skipped),
    }


def _write_table(ws, head, rows):
    ws.append(head)
    for c in ws[1]:
        c.font, c.fill = BOLD, HEAD_FILL
    for row in rows:
        ws.append(row)
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def _formats(ws, columns, types):
    for i, c in enumerate(columns, start=1):
        fmt = {"number": "#,##0.########", "date": "yyyy-mm-dd"}.get(types.get(c))
        if fmt:
            for (cell,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                cell.number_format = fmt


def _number_cols(ws, cols):
    for i in cols:
        for (cell,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
            if _is_num(cell.value):
                cell.number_format = "#,##0.########"


def _autowidth(ws):
    for col in ws.columns:
        w = max((len(str(c.value)) for c in col if c.value is not None), default=4)
        ws.column_dimensions[col[0].column_letter].width = min(max(8, w * 1.4 + 2), 48)


def main(argv=None):
    ap = argparse.ArgumentParser(prog="xlmerge", description="여러 엑셀·CSV를 하나로 합치고 검산 시트를 붙입니다.")
    ap.add_argument("out", help="만들 엑셀 파일 (.xlsx)")
    ap.add_argument("inputs", nargs="+", help="합칠 .csv/.tsv/.txt/.xlsx 파일 또는 폴더")
    ap.add_argument("--rules", help="열 이름 맞춤·형식·중복 기준을 적은 JSON 파일")
    ap.add_argument("--dedupe-on", help="중복을 판단할 열 (쉼표로 구분). 기본은 모든 열")
    ap.add_argument("--no-dedupe", action="store_true", help="중복 행을 지우지 않음")
    ap.add_argument("--lang", choices=LABELS, default="ko", help="시트 이름, 머리글과 오류 메시지 언어 / workbook labels and errors (default: ko)")
    ap.add_argument("--json", action="store_true", help="검산 결과를 JSON으로 출력")
    ap.add_argument("--version", action="version", version=f"xlmerge-checksum {__version__}")
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    a = ap.parse_args(argv)
    if not a.out.lower().endswith(".xlsx"):
        ap.error(MESSAGES[a.lang]["output"])
    try:
        rep = merge(a.inputs, a.out, rules=a.rules,
                    dedupe_on=[c.strip() for c in a.dedupe_on.split(",")] if a.dedupe_on else None,
                    dedupe=not a.no_dedupe, lang=a.lang)
    except InputError as e:
        print(f"xlmerge: {MESSAGES[a.lang]['error']}: {e}", file=sys.stderr)
        return 2
    if a.json:
        print(json.dumps(rep, ensure_ascii=False, default=str))
    else:
        print(f"{a.out}: rows_in={rep['rows_in']} duplicates={rep['duplicates']} rows_out={rep['rows_out']} "
              f"needs_check={rep['needs_check']} check_ok={rep['check_ok']}/{rep['check_total']}")
        labels = LABELS[a.lang]
        for s, v in rep["sums"].items():
            print(f"  {s}: {labels['headers'][0]} {v['before']:,} - {labels['duplicates']} {v['duplicates']:,} "
                  f"= {labels['merged']} {v['after']:,}")
    return 0 if rep["check_ok"] == rep["check_total"] else 1


if __name__ == "__main__":
    sys.exit(main())
