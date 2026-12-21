import json

from openpyxl import load_workbook

import xlmerge


def merge_files(paths, rules_text, dedupe_on, no_dedupe, lang="ko"):
    out = "/tmp/out.xlsx"
    try:
        rules = json.loads(rules_text) if rules_text.strip() else None
    except json.JSONDecodeError as e:
        return json.dumps({"error": f"규칙 JSON을 읽지 못했습니다: {e}"}, ensure_ascii=False)
    try:
        report = xlmerge.merge(paths, out, rules=rules,
                               dedupe_on=[c.strip() for c in dedupe_on.split(",") if c.strip()] or None,
                               dedupe=not no_dedupe, lang=lang)
    except xlmerge.InputError as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)
    labels = xlmerge.LABELS[lang]
    wb = load_workbook(out, read_only=True)
    checksum = [list(r) for r in wb[labels["checksum"]].iter_rows(values_only=True)]
    preview = [list(r) for r in wb[labels["merged"]].iter_rows(max_row=11, values_only=True)]
    wb.close()
    return json.dumps({"report": report, "sheets": wb.sheetnames, "checksum": checksum, "preview": preview,
                       "version": xlmerge.__version__}, ensure_ascii=False, default=str)
