#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Create a SHA-256 manifest for source materials before editing."""
from __future__ import annotations
import argparse
import hashlib
import json
import os
from datetime import datetime, timezone
from pathlib import Path


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def main() -> int:
    ap = argparse.ArgumentParser(description="Freeze source materials with SHA-256 manifest")
    ap.add_argument("source", help="source directory")
    ap.add_argument("--out", default="_freeze/manifest.json", help="output manifest JSON")
    ap.add_argument("--include-hidden", action="store_true", help="include hidden files")
    args = ap.parse_args()

    src = Path(args.source).resolve()
    if not src.is_dir():
        raise SystemExit(f"source directory not found: {src}")
    out = Path(args.out).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    files = []
    for dirpath, dirnames, filenames in os.walk(src):
        if not args.include_hidden:
            dirnames[:] = [d for d in dirnames if not d.startswith(".")]
        for fn in sorted(filenames):
            if not args.include_hidden and fn.startswith("."):
                continue
            p = Path(dirpath) / fn
            if p.resolve() == out:
                continue
            try:
                st = p.stat()
            except OSError:
                continue
            files.append({
                "path": str(p.relative_to(src)).replace("\\", "/"),
                "bytes": st.st_size,
                "mtime": datetime.fromtimestamp(st.st_mtime, tz=timezone.utc).isoformat(),
                "sha256": sha256_file(p),
            })
    files.sort(key=lambda x: x["path"])
    manifest = {
        "created_at": datetime.now(tz=timezone.utc).isoformat(),
        "source": str(src),
        "count": len(files),
        "total_bytes": sum(x["bytes"] for x in files),
        "files": files,
    }
    out.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"frozen {len(files)} files -> {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
