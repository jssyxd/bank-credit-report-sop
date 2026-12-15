#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generic DOCX scanner for credit-report audit: forbidden phrases, placeholders, leading URLs, table inventory."""
from __future__ import annotations
import argparse
import json
import re
from pathlib import Path

try:
    import docx
    from docx.table import _Cell
except Exception as exc:  # pragma: no cover
    raise SystemExit("python-docx is required: pip install python-docx") from exc


DEFAULT_FORBIDDEN = [
    "报告模版",
    "**年",
    "***",
    "根据正式版报告测算",
    "原表仅列示",
    "*风险",
]
DEFAULT_PLACEHOLDERS = ["待补充", "待验证", "待重算", "待核实", "待确认"]


def cell_text(tc, table) -> str:
    try:
        return _Cell(tc, table).text.strip()
    except Exception:
        return "".join(tc.itertext()).strip()


def main() -> int:
    ap = argparse.ArgumentParser(description="Scan DOCX for audit issues")
    ap.add_argument("docx", help="target .docx file")
    ap.add_argument("--json", action="store_true", help="output JSON")
    ap.add_argument("--extra-forbidden", action="append", default=[], help="extra forbidden phrase")
    ap.add_argument("--fail-on-placeholder", action="store_true", help="return nonzero if placeholders exist")
    args = ap.parse_args()

    path = Path(args.docx)
    if not path.is_file():
        raise SystemExit(f"file not found: {path}")
    doc = docx.Document(str(path))
    forbidden = DEFAULT_FORBIDDEN + list(args.extra_forbidden or [])

    hits = {k: [] for k in forbidden}
    placeholder_counts = {k: 0 for k in DEFAULT_PLACEHOLDERS}
    leading_urls = []
    paragraph_count = 0
    table_count = len(doc.tables)

    for i, p in enumerate(doc.paragraphs):
        txt = p.text.strip()
        if not txt:
            continue
        paragraph_count += 1
        if re.match(r"^(www\.|https?://)", txt, re.I):
            leading_urls.append({"paragraph": i, "text": txt[:160]})
        for k in forbidden:
            if k in txt:
                hits[k].append({"location": f"P{i}", "text": txt[:200]})
        for k in DEFAULT_PLACEHOLDERS:
            if k in txt:
                placeholder_counts[k] += txt.count(k)

    tables_info = []
    for ti, tb in enumerate(doc.tables):
        rows = len(tb.rows)
        try:
            cols = len(tb.columns)
        except Exception:
            cols = max((len(r._tr.tc_lst) for r in tb.rows), default=0)
        header = []
        if rows:
            header = [cell_text(tc, tb) for tc in tb.rows[0]._tr.tc_lst]
        head_text = " | ".join(header)[:180]
        for ri, row in enumerate(tb.rows):
            for ci, tc in enumerate(row._tr.tc_lst):
                txt = cell_text(tc, tb)
                if not txt:
                    continue
                for k in forbidden:
                    if k in txt:
                        hits[k].append({"location": f"T{ti}[{ri},{ci}]", "text": txt[:200]})
                for k in DEFAULT_PLACEHOLDERS:
                    if k in txt:
                        placeholder_counts[k] += txt.count(k)
        tables_info.append({"index": ti, "rows": rows, "cols": cols, "header": head_text})

    forbidden_total = sum(len(v) for v in hits.values())
    report = {
        "file": str(path),
        "paragraphs_nonempty": paragraph_count,
        "table_count": table_count,
        "forbidden_total": forbidden_total,
        "forbidden_hits": {k: v for k, v in hits.items() if v},
        "placeholder_counts": placeholder_counts,
        "leading_url_hits": leading_urls,
        "tables": tables_info,
    }

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"File: {path}")
        print(f"Paragraphs: {paragraph_count}, Tables: {table_count}")
        print(f"Forbidden hits: {forbidden_total}")
        for k, v in report["forbidden_hits"].items():
            print(f"  [{k}] {len(v)} hit(s), first={v[0]['location']}")
        print("Placeholders:", placeholder_counts)
        print("Leading URL hits:", len(leading_urls))
        for t in tables_info:
            print(f"  T{t['index']}: {t['rows']}x{t['cols']} {t['header'][:100]}")

    fail = forbidden_total > 0 or (args.fail_on_placeholder and any(placeholder_counts.values()))
    return 1 if fail else 0


if __name__ == "__main__":
    raise SystemExit(main())
