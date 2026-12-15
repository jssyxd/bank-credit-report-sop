#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Check workspace prerequisites for credit-report-update workflow."""
from __future__ import annotations
import argparse
import importlib.util
import json
import os
import shutil
import sys
from pathlib import Path


REQUIRED_MODULES = [
    ("fitz", "pymupdf"),
    ("docx", "python-docx"),
    ("openpyxl", "openpyxl"),
    ("xlrd", "xlrd"),
]
OPTIONAL_MODULES = [
    ("olefile", "olefile"),
    ("win32com", "pywin32 (Word COM)"),
    ("rapidocr_onnxruntime", "rapidocr-onnxruntime (scanned PDF OCR)"),
]
OPTIONAL_COMMANDS = [
    ("herdr", "herdr"),
    ("agent-reach", "agent-reach"),
    ("curl", "curl"),
    ("anydoc", "anydoc"),
    ("pandoc", "pandoc"),
    ("soffice", "LibreOffice"),
    ("libreoffice", "LibreOffice"),
]
CRITICAL_SKILLS = [
    "convert-documents-to-markdown",
    "extract-financial-statements",
    "build-financial-summary-xlsx",
    "credit-report-audit",
]
RECOMMENDED_SKILLS = [
    "docx",
    "xlsx",
    "pdf",
    "humanizer",
    "agent-reach",
    "herdr",
    "herdr-parallel-ocr-team",
]


def find_skill(name: str, workspace: Path) -> str | None:
    dirs = [
        Path.home() / ".omp" / "agent" / "skills" / name,
        workspace / "skills" / name,
        Path.home() / ".claude" / "skills" / name,
    ]
    for d in dirs:
        if (d / "SKILL.md").is_file():
            return str(d)
    return None


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--json", action="store_true", help="output JSON")
    ap.add_argument("--workspace", default=os.getcwd(), help="workspace root")
    args = ap.parse_args()
    workspace = Path(args.workspace).resolve()

    modules = {}
    missing_required_modules = []
    for mod, label in REQUIRED_MODULES:
        ok = importlib.util.find_spec(mod) is not None
        modules[mod] = {"ok": ok, "label": label, "required": True}
        if not ok:
            missing_required_modules.append(mod)
    for mod, label in OPTIONAL_MODULES:
        ok = importlib.util.find_spec(mod) is not None
        modules[mod] = {"ok": ok, "label": label, "required": False}

    commands = {}
    for cmd, label in OPTIONAL_COMMANDS:
        path = shutil.which(cmd)
        commands[cmd] = {"ok": bool(path), "path": path, "label": label}

    skills = {}
    for sk in CRITICAL_SKILLS:
        skills[sk] = {"path": find_skill(sk, workspace), "required": True}
    for sk in RECOMMENDED_SKILLS:
        skills[sk] = {"path": find_skill(sk, workspace), "required": False}

    missing_critical_skills = [k for k in CRITICAL_SKILLS if not skills[k]["path"]]
    word_com = modules["win32com"]["ok"]
    soffice = bool(commands["soffice"]["ok"] or commands["libreoffice"]["ok"])
    office_ok = word_com or soffice
    env = {
        "HERDR_ENV": os.environ.get("HERDR_ENV", ""),
        "herdr_active": os.environ.get("HERDR_ENV") == "1" and bool(commands.get("herdr", {}).get("ok")),
    }

    critical_problems = []
    if missing_required_modules:
        critical_problems.append("missing Python modules: " + ", ".join(missing_required_modules))
    if not office_ok:
        critical_problems.append("need Microsoft Word (win32com) or LibreOffice (soffice) for .doc conversion")
    if missing_critical_skills:
        critical_problems.append("missing critical skills: " + ", ".join(missing_critical_skills))

    report = {
        "ok": not critical_problems,
        "workspace": str(workspace),
        "python": sys.version.split()[0],
        "modules": modules,
        "commands": commands,
        "env": env,
        "office": {"word_com": word_com, "libreoffice": soffice, "ok": office_ok},
        "skills": skills,
        "critical_problems": critical_problems,
        "notes": [
            "Use LibreOffice headless or docx-author if win32com is unavailable.",
            "Use web_search + curl if agent-reach is unavailable.",
            "Use task subagents instead of herdr panes when HERDR_ENV != 1 or herdr is absent.",
            "rapidocr is only needed for scanned PDFs.",
        ],
    }

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"Python: {report['python']}")
        print("Modules:")
        for k, v in modules.items():
            print(f"  [{'OK' if v['ok'] else 'MISS'}] {k} ({v['label']})")
        print("Commands:")
        for k, v in commands.items():
            print(f"  [{'OK' if v['ok'] else 'MISS'}] {k} ({v['path'] or 'not found'})")
        print("Skills:")
        for k, v in skills.items():
            tag = "OK" if v["path"] else ("MISS" if v["required"] else "warn")
            print(f"  [{tag}] {k} ({v['path'] or 'not found'})")
        print("Office:", report["office"])
        print("HERDR:", env)
        if critical_problems:
            print("CRITICAL:")
            for item in critical_problems:
                print("  -", item)
        else:
            print("Environment check: PASS")
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
