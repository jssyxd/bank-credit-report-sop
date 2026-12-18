# 生成与校验模式（单一数据源 → 三件一致）

## 0. 为什么

正文版 docx / pdf / md 三件手工维护必然分叉（历史事故：md 写 A+、docx 仍是 AA+）。**所有内容必须由一个数据源生成。**

```
_work/fin_scheme/out/
├─ content.py            # 唯一数据源：章节常量、表格数据、注记文本
├─ build_fin_scheme.py   # 正文版生成器（docx + md）
├─ build_shenyi.py       # 审议表版生成器（docx + md）
└─ ...                   # 渲染与校验脚本
```

- `content.py` 只放数据与注记，不放排版逻辑；表格用二维数组，注记用常量。
- 两个 builder 共用 `content.py` 与同一套 `md_table()` / `add_table()` 渲染函数，保证两版一致。
- 改动流程：改 `content.py` → 重跑两个 builder → 转 PDF → 逐页看图 → 复检。

## 1. content.py 骨架

```python
# -*- coding: utf-8 -*-
NOTE_DECLARE = (
    "\n注：[是否新客户] 按本方案口径填 [是] -- 2025年12月已批复授信、期间未用信，"
    "本次为原批复到期后重新申报；服务方案编号、申报时间、客户经理主管及审议委秘书"
    "以分行实际分配及在任人员为准。\n"
)
DECLARE_GRID = [                       # 申报信息 4 行 × 6 列，位次照历史审议表
    ["服务方案编号", "上海分行-2026-XXXX（客户全称）", "客户名称", "客户全称", "", ""],
    ["是否新客户", "是", "拟申报授信额度（万元）", "40000.00", "经营单位", "嘉定支行"],
    ["一级分行", "上海分行", "二级分行", "", "申报时间", "2026-12-18"],
    ["主办", "姓名", "经营单位客户经理主管", "姓名", "分行审议委员会秘书", "甲,乙"],
]
DECLARE_WIDTHS = [2.3, 3.9, 2.5, 2.4, 2.1, 2.4]   # cm，固定列宽，不随内容自适应
PEER_TABLE = {"header": ["同业合作银行", "授信金额", "用信金额", "关联关系", "备注"], "rows": [...]}
```

规则：
- 表下注（`NOTE_*`）与 md 的 `> 注：` 行一一对应，两者共用同一常量。
- 「--」「公开渠道未获取」「XXXX」等占位只在常量里出现一次，md 与 docx 自动同步。
- 数字一律用字符串写入（避免浮点格式化差异），需要计算的值在写入前算好并固定。

## 2. builder 骨架

```python
from docx import Document
from docx.shared import Cm

def add_kv_table(doc, rows, widths=None):
    t = doc.add_table(rows=0, cols=len(rows[0]))
    t.style = "Table Grid"
    for r in rows:
        cells = t.add_row().cells
        for c, v in zip(cells, r):
            c.text = v
    if widths:
        fix_widths(t, widths)      # 逐列 set width，禁止 autofit
    return t

def md_table(header, rows):
    out = ["| " + " | ".join(header) + " |", "| " + " | ".join(["---"] * len(header)) + " |"]
    for r in rows:
        out.append("| " + " | ".join(str(x) for x in r) + " |")
    return "\n".join(out)
```

- 章节标题用 `add_heading(doc, "一、申报信息", level=1)`，md 用 `## 一、申报信息`，层级一一对应。
- 数字列右对齐：`cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT`。
- 禁止 `table.autofit = True`；宽表按 A4 版心（宽 16.0 cm 左右）分配列宽。

## 3. docx → PDF 与逐页检视

```bash
python - <<'PY'
import os, win32com.client as w
app = w.DispatchEx("Word.Application"); app.Visible = False
for src, dst in [("方案.docx", "方案.pdf")]:
    d = app.Documents.Open(os.path.abspath(src)); d.SaveAs(os.path.abspath(dst), FileFormat=17); d.Close()
app.Quit()
PY
```

渲染后必须看图确认（不是只看文本抽取）：
- 表头不孤悬页底；
- 表格不跨页断行（宽表改列宽或字号，不靠拆行）；
- 数字不断行、不溢出单元格；
- 金额列右对齐，单位行与注记行紧跟表格；
- 页眉页脚、页码正常。

PDF 文本抽取顺序 ≠ 表格位次（抽取会按内容流重排），**字段位次与字段名必须以渲染图为准**。

## 4. 三件一致校验

```bash
python skills/financial-service-plan/scripts/check_plan.py <方案.md> --decisions 待决策清单.md
python - <<'PY'
import re, zipfile
for f in ["正文版.docx", "审议表版.docx"]:
    x = zipfile.ZipFile(f).read("word/document.xml").decode("utf-8")
    x = re.sub(r"<[^>]+>", "", x)
    print(f, "A+" in x, "AA+" in x)
PY
```

同一数字在 md 与 docx 中必须同时出现；变更后整体重建，不允许单点手改某一格式。

## 5. 交付清单

- [ ] 正文版 docx / pdf / md（内容一致）
- [ ] 审议表版 docx / pdf / md（内容一致）
- [ ] 待决策清单.md
- [ ] 审议表字段填写指引.md
- [ ] 工作区目录索引已同步（文件名、页数、配套件）
- [ ] 两类复核结论已逐条落地并记录
- [ ] 占位符全部登记在待决策清单
