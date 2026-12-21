# -*- coding: utf-8 -*-
"""从 .doc / .docx 授信报告（或空白模板/样本）中提取内嵌 Excel 对象，用于先学习模板的单元格布局与公式。

授信报告末尾的「借款人营运资金量及新增流动资金贷款额度估算」（表1）与「最高风险控制额度测算」（表2）
在 Word 里通常是 OLE 嵌入的 xlsx 对象：
  - .docx：zip 包内 word/embeddings/*.xlsx（或 *.bin，首字节 PK）
  - .doc（Word 97-2003，OLE 复合文档）：ObjectPool/<n>/package 或 Package 流，内容为 xlsx（首字节 PK）；
    少数「Package」是再包一层的 OLE 复合文档，需解两层。

用法：
  python extract_embedded_tables.py <报告.doc|报告.docx> --outdir out_emb [--dump]
  python extract_embedded_tables.py <报告.doc> --outdir out_emb --dump --sheet 1

依赖：olefile（仅 .doc 需要）；openpyxl（--dump 需要）。
"""
import argparse
import io
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")


def _save(data: bytes, outdir: str, idx: int, src: str):
    out = os.path.join(outdir, f"emb_{idx:02d}.xlsx")
    with open(out, "wb") as f:
        f.write(data)
    return out


def extract_docx(path: str, outdir: str):
    import zipfile

    saved = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.startswith("word/embeddings/"):
                continue
            data = z.read(name)
            if data[:2] != b"PK":
                continue
            out = _save(data, outdir, len(saved) + 1, name)
            saved.append((name, out))
    return saved


def extract_doc(path: str, outdir: str):
    import olefile

    saved = []
    ole = olefile.OleFileIO(path)
    try:
        for entry in ole.listdir():
            name = "/".join(entry)
            low = name.lower()
            # 只取 package 流；EPRINT 是打印预览缓存，不是可编辑表格
            if not (low.endswith("/package") or low == "package"):
                continue
            data = ole.openstream(entry).read()
            if data[:2] == b"PK":
                out = _save(data, outdir, len(saved) + 1, name)
                saved.append((name, out))
            elif data[:4] == b"\xd0\xcf\x11\xe0":
                # Package 再包一层 OLE 复合文档：继续找其中的 zip/xlsx
                inner = olefile.OleFileIO(io.BytesIO(data))
                try:
                    for e2 in inner.listdir():
                        d2 = inner.openstream(e2).read()
                        if d2[:2] == b"PK":
                            out = _save(d2, outdir, len(saved) + 1, name + "::" + "/".join(e2))
                            saved.append((name + "::" + "/".join(e2), out))
                finally:
                    inner.close()
    finally:
        ole.close()
    return saved


def dump_xlsx(path: str, sheet_filter=None):
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=False)
    print(f"\n######## {os.path.basename(path)}  sheets={wb.sheetnames}")
    for i, ws in enumerate(wb.worksheets, 1):
        if sheet_filter and i not in sheet_filter:
            continue
        if ws.max_row <= 1 and ws.max_column <= 1:
            continue
        print(f"--- [{i}] {ws.title}  dims={ws.dimensions}")
        for row in ws.iter_rows():
            vals = [(c.coordinate, c.value) for c in row if c.value not in (None, "")]
            if vals:
                print(vals)


def main():
    ap = argparse.ArgumentParser(description="从 .doc/.docx 提取内嵌 Excel 并打印单元格公式")
    ap.add_argument("doc", help="授信报告/模板路径（.doc 或 .docx）")
    ap.add_argument("--outdir", default="extracted_emb", help="输出目录（默认 extracted_emb）")
    ap.add_argument("--dump", action="store_true", help="打印每个内嵌表的单元格与公式")
    ap.add_argument("--sheet", default="", help="仅打印指定序号的工作表，如 1 或 1,3")
    args = ap.parse_args()

    os.makedirs(args.outdir, exist_ok=True)
    ext = os.path.splitext(args.doc)[1].lower()
    if ext == ".docx":
        saved = extract_docx(args.doc, args.outdir)
    elif ext == ".doc":
        saved = extract_doc(args.doc, args.outdir)
    else:
        raise SystemExit("只支持 .doc / .docx（PDF 版报告无内嵌表公式可提取）")

    if not saved:
        print("未发现内嵌 Excel 对象。旧版 .doc 若表格是普通 Word 表格（非 OLE），请改用 anydoc 转 Markdown 读。")
        return
    for src, out in saved:
        print(f"提取: {src} -> {out}")
    if args.dump:
        filt = {int(x) for x in args.sheet.split(",") if x.strip()} or None
        for _, out in saved:
            try:
                dump_xlsx(out, filt)
            except Exception as e:  # noqa: BLE001
                print(f"  [跳过] {out}: {e}")


if __name__ == "__main__":
    main()
