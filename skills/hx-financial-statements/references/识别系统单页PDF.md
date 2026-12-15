# 识别系统专用单页 PDF —— 交付银行自动识别系统的版式

## 背景（踩坑记录）

把填好的 hx 版 xlsx 转成 PDF 交给银行**自动识别/上传系统**时，系统对部分科目读错：
- "营业总收入 / 营业总成本 / 经营活动现金流入小计" 被识别为 **0.00**；
- 逐字符比对 xlsx 摘要、科目名、数值后确认：**xlsx 内容正确，问题在上传文档的识别环节**。

原因：识别系统按**示范模板版式**做版式匹配。示范模板是"**项目 | 注释 | 本期数**"单值列、无补充资料、分节行独立成行；若交付 PDF 用"本期/上期"双值列、带 ANNEX 补充数据行、平衡行、现金流量表补充资料，系统会错位/漏读。

处理：**不要改数据掩盖问题**，而是为识别系统专门生成一份"识别友好"单页三表 PDF，同时保留源 xlsx 做全量核对。

## 识别友好版式规则（都要满足）

1. **每套 3 页，每页一张表、不跨页**：资产负债表 / 利润表 / 现金流量表各一页。
2. **单值列**：表头固定为 `项目 | 注释 | 本期数`，避免"本期/上期"双列被识别系统错列。
3. **去掉冗余行**：
   - 不含 `ANNEX` 补充数据行、`BS00`/`BS88` 平衡检查行；
   - 不含现金流量表补充资料（`CF` 前缀行：CF32–CF57 等"不涉及现金收支/现金及现金等价物净增加情况"）。
4. **空值一律写 `0.00`**：源表未披露的科目不留空单元格（空单元格易被识别系统跳过或错位）。
5. **分节行渲染为整行分节标题**：如"一、经营活动产生的现金流量："整行灰底，而不是和数据行混排。
6. **同名分节行去重**：若分节标题与某数据行同名（如"资产合计"既是分节又是数据行），删除分节行，避免识别系统取到无值的分节行。
7. **科目名去换行/空格**：源科目名里的换行/多空格会触发 OCR 断行，取数前 `re.sub(r"\s+","",name)` 归一。
8. **字体子集化嵌入**：用 `fitz.Font(fontfile=...)` + `page.insert_text` 渲染，字体随 PDF 子集嵌入（单页 PDF 体积小、无字体缺字风险）。
9. **数值取"已审计"列**：含本部派生行、利润分配段、综合收益归母拆分等最终值，不是原始提取值。

## 生成脚本要点（可复用骨架）

```python
import fitz
from openpyxl import load_workbook

FR = fitz.Font(fontfile="C:/Windows/Fonts/simsun.ttc")   # 宋体
FB = fitz.Font(fontfile="C:/Windows/Fonts/simhei.ttf")   # 黑体（表头/分节）
PW, PH = 595.44, 841.68                                  # A4
GRAY = (0.86, 0.90, 0.94)                                # 分节行灰底
SKIP_BAND = {"平衡", "损益表", "资产负债表", "现金流量表"}  # 分节标题剔除集

def collect(ws):
    """返回 [(kind, text, value)]，kind: band(分节)/row(数据行)"""
    raw, labels = [], set()
    for r in range(3, ws.max_row + 1):
        code, name, val = ws.cell(r,1).value, ws.cell(r,2).value, ws.cell(r,3).value
        code = str(code or "").strip()
        if code.startswith(("ANNEX","CF")) or code in ("BS00","BS88"):
            continue                                  # 去补充/平衡/现金流补充资料
        if name is None:
            txt = code.split(" - ",1)[1].strip() if " - " in code else code
            if txt in SKIP_BAND or "补充资料" in txt or "不涉及现金收支" in txt:
                continue
            raw.append(("band", txt, None))
        else:
            nm = re.sub(r"\s+", "", str(name))        # 科目名归一，防断行
            labels.add(nm); raw.append(("row", nm, val))
    return [x for x in raw if not (x[0]=="band" and x[1] in labels)]  # 同名分节去重

def fmt(v):                                           # 空值→"0.00"
    if v is None or v == "": return "0.00"
    try: return f"{float(str(v).replace(',','')):,.2f}"
    except ValueError: return v
```

渲染时：`row` 行画 `项目(左) | 注释(空) | 本期数(右)` 三列文本；`band` 行整行灰底 + 黑体分节标题。

## 与源数据的关系（不可省）

- 识别 PDF 只服务于"上传识别"这一条交付路径，**不是数据底稿**；
- 仍保留并核对源 xlsx：全量非零科目抽核 + 版式渲染目检 + 恒等式校验（资产=负债+权益、利润链条、现金流三段）；
- 发现识别异常先分层定位（源数据 → 抽取映射 → 模板/系统识别 → 排版），不要直接改数字掩盖。

## 验证

- 生成后逐页渲染 PNG 目检：单值列对齐、分节行灰底、无空白单元格、无补充资料行；
- 用识别系统（或样板 PDF 对比）回读，确认"营业总收入/营业总成本/经营现金流入小计"不再读 0。
