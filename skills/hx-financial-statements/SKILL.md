---
name: hx-financial-statements
description: 把 PDF / 审计报告 / 年报季报 / Excel / Word 等各类格式的财务报表，转写为银行授信系统"hx 版本"财务报表模板（资产负债表 + 利润及利润分配表 + 现金流量表，按科目编码 ZCFZ/SY/XJ 落位），并做数值核实与勾稽校验（资产=负债+权益、利润链条、现金流三段、未分配利润跨表一致），输出可直接用于授信申报的 xlsx 与存疑映射清单。触发场景：用户要求"按报表模板填写""写成 hx 版本""转成授信系统报表""填 报表-模板.xlsx""财务报表核实勾稽""利润分配倒轧"。
---

# hx 版本财务报表工作流（取数 → 填表 → 重算 → 勾稽 → 交付）

适用于"把任意格式的财务报表变成银行信贷系统（hx）报表模板"这一类活：
源文件是 PDF 年报/季报/半年报/审计报告、Excel 中间表或 Word；
目标是《报表-模板.xlsx》一类带**科目编码**的授信报表模板；
交付物 = 每套报表一份填好的 xlsx + 一份写明存疑映射的说明 md。

> **开工前先读 [references/准备工作清单.md](references/准备工作清单.md)**：逐项核对"源财报（合并+母公司）、空白模板、示范样例、依赖、利润分配 6 参数、EPS 股数口径"是否备齐。备不齐就直接动手，会卡在倒轧/勾稽/重算上返工。

## 0. 第一步（强制）：检测 / 安装 / 执行 anydoc

> **本流程以 anydoc 为前置**：先检测本地是否已有 anydoc skill（来源 https://github.com/firecrawl/anydoc ），**没有则自动安装，然后自动执行**，把源文档转成 Markdown 文本底稿，供后续取数与复核。

```bash
S="<skill>/scripts"
python "$S/bootstrap_anydoc.py" --check                    # 检测：官方 skill 目录 + Python 绑定
python "$S/bootstrap_anydoc.py" --install                  # 缺什么装什么（pip install firecrawl-anydoc / 下载官方 SKILL.md）
python "$S/bootstrap_anydoc.py" --convert "源文件.pdf" -o "_work/_md/源文件.md"   # 自动执行转换
```

- 检测项：官方 skill 目录（`~/.omp|~/.claude|~/.codex/agent/skills/convert-documents-to-markdown/SKILL.md`）+ Python 模块 `anydoc`（PyPI 包名 `firecrawl-anydoc`）。
- 安装：模块缺失 → `pip install firecrawl-anydoc`；skill 缺失 → 从 anydoc 仓库下载 `skills/convert-documents-to-markdown/SKILL.md`。
- 执行：优先 Python 绑定 `anydoc.to_markdown()`；绑定失败或不支持时回退 `npx -y @firecrawl/anydoc`。
- **扫描件/图片页** anydoc 返回 `NeedsOcrError`（退出码 3），改走 OCR 管线（见 `extract-financial-statements` skill 的 `scripts/ocr_page.py`），不要手工逐页读。

## 1. 摸清 hx 模板结构（不要凭感觉填格）

> 空白模板底座已随本 skill 入库：`assets/报表-模板.xlsx`（243 个科目编码 + 59 个公式格，0 数值）。本轮若用户未另给模板，直接用 `assets/报表-模板.xlsx`；给的是 `.docx`（如 `财务报表样板.docx`），先确认三表结构与该 xlsx 一致。

```bash
python "$S/dump_template.py" 报表-模板.xlsx --codes        # 科目编码 -> 行号 -> 科目名
python "$S/dump_template.py" 报表-模板.xlsx --out structure.json
```

典型结构（hx 模板族）：

| sheet | 科目编码列 | 数值列 | 说明 |
|---|---|---|---|
| 资产负债表 | B / F 两栏 | C,D（年末/年初）| G,H | 左右双栏，公式格在合计行 |
| 利润表 | C / G 两栏 | D,E（本年/上年）| H,I | 右栏是利润分配 + EPS |
| 现金流量表 | B | C（金额）| 单栏 | 模板多无"上年"列 |

- **公式格不可写**：合计行自带勾稽公式，写进去会被覆盖；脚本自动识别并跳过（报告里的 `skipped_formula`）。
- **表头文字"科目编码"不是科目编码**：只有匹配 `^(ZCFZ|SY|XJ|CF|ANNEX|BS)` 的才是数据行，否则会把表头当科目写 0。
- 表头信息格：`编制单位` 右侧的公司名格、`yyyy` 格式的报表日格、`报表类型`/`年报-半年报-季报` 右侧格（脚本自动定位，见 `hx_template.header_slots`）。

## 2. 源数据 → 标准 JSON（唯一数据源）

每套报表一个 key，三张表各一个字典，值为 `[科目名, 本期数, 上期数]`：

```json
{"2025年报_合并": {
   "资产负债表": {"ZCFZ01": ["货币资金", 2377113084.72, 1836721352.98]},
   "损益表":     {"SY01": ["一、营业总收入", 24326466639.93, 18594055888.73]},
   "现金流量表": {"XJ01": ["销售商品、提供劳务收到的现金", 2126813002.30]}}}
```

规则：
- 数值用**元**；空白/`-`/斜杠 → 0；字符串带千分位保留原样，脚本会解析。
- **只取任务口径那一套**：同一份报告里合并与母公司是两套，各做一份，核对表头后再取数。
- 科目编码用模板里的编码（`ZCFZxx` 资产负债表 / `SYxx` 利润表 / `XJxx` 现金流量表），源表科目名做别名映射。
- 每套数据附口径注释：期间（本期/上年）、合并 or 母公司、来源文件与页码。

## 3. 填表（只写输入格）

```bash
python "$S/fill_hx_template.py" --template 报表-模板.xlsx --data mapped.json \
       --config sets.json --outdir out/
```

- 复制模板 → 写数 → 另存；**模板原有公式一个不动**。
- **模板有、源表无的科目写 0**（银行/保险专用科目、母公司无少数股东权益等），不留空。
- 表头：编制单位、报表日（默认写文本）、报表类型（合并/单体）、期间类型（年报/半年报/季报）、现金流量表标题（合并/母公司）。
- `config` 结构见 `references/example_config.json`：
  - `company` / 每套的 `out`、`scope`、`period_type`、`end_date`、`cf_title`；
  - `profit_dist`：**利润分配 4 行**（期初未分配利润 / 提取盈余公积 / 应付普通股股利 / 转作资本），源利润表不披露，需倒轧：
    `应付普通股股利 = 归母净利 + 期初未分配利润 - 提取盈余公积 - 期末未分配利润`
    （脚本自动算并写 `fill_report.json` 的 `derived`，同时用资产负债表未分配利润交叉校验）。
    `prior` 列的期初/期末不在资产负债表数据里，必须在 config 里给。
- `extra_checks`：单套专属的额外勾稽项（母公司"营业总成本=分项和"这类）。

## 4. 用 Excel 重算（公式才有缓存值）

openpyxl 保存后公式没有计算值，必须让 Excel 算一遍：

```python
xl = win32.Dispatch('Excel.Application'); xl.Visible = False
wb = xl.Workbooks.Open(path); xl.CalculateFullRebuild(); wb.Save(); wb.Close()
```

`recalc_verify.py` 已内置这一步（`--no-recalc` 可跳过）。

## 5. 勾稽核实（交付前必须全过）

```bash
python "$S/recalc_verify.py" --data mapped.json --config sets.json --dir out/
```

- 检查表在 `references/default_checks.json`（可复制后按模板改单元格）。
- 默认 55 项/套：资产=负债+权益、各段合计、营业利润→利润总额→净利润→归母净利、其他综合收益与综合收益、**利润表期末未分配利润 = 资产负债表未分配利润**、现金流三段流入/流出/净额与期末现金、EPS。
- `srcs` 是"任一存在即用"（合并/本部通用）；源数据缺该项时显示 `SKIP(无源)`，需自行判断是否可接受。
- 退出码非 0 = 有 DIFF/MISSING，必须修到 0。

## 6. 交付

1. 填好的 xlsx：`公司名_报表日+口径财务报表_按模板填写.xlsx`（每套一份）。
2. 说明 md（`按模板填写说明与存疑映射.md`）：填写方式、列口径、勾稽结果、**存疑映射清单**。
3. 存疑清单每条要写清：科目 → 源表对应行 → 处理方式 → 依据/风险。常见项见 `references/勾稽清单与口径规则.md`。
4. 若交付对象是银行**自动识别/上传系统**，按 [references/识别系统单页PDF.md](references/识别系统单页PDF.md) 另生成一份"识别友好"单页 PDF（单值列、去补充/平衡行、空值写 0.00、分节行灰底、同名分节去重、字体子集嵌入）；识别 PDF 只服务上传识别，源 xlsx 仍是数据底稿，二者都要保留并核对。

## 7. 实战踩坑清单（都踩过）

- **"科目编码"表头行被当数据行**：模板表头行的"科目编码"不匹配编码正则，必须用正则过滤。
- **中期报告的期间口径**：资产负债表"年初数"= 上年末，利润表"上年数"= 上年同期，两者是**不同期**，源表结构如此，不是填错。
- **中期报告上年同期期末未分配利润**不在资产负债表数据里（只有本期末/上年末），要单独取数填 config。
- **倒轧的应付股利 ≠ 现金流"分配股利支付的现金"**（后者含少数股东股利与利息），差额要在存疑清单里说明。
- **母公司利润表不披露 EPS**：需自行推算并标注为推算值（合并是披露值）。
- **EPS 股数口径跨期不可比**：定增、转增、激励行权都会改股数；上年同期数在源报告里常已按新口径重述。写清楚每期用哪套股数。
- **旧准则/新准则行名不同**：模板里其他综合收益明细仍是旧准则行名，金额落在新准则行；先确认模板行序再填。
- **合计行公式会同时加"其他综合收益"和"外币报表折算差额"**：公司只列前者时，把后者置 0，否则重复计算。
- **openpyxl 读 data_only=True 必须先重算**，否则读到的是 None。
- **验证要用回读的缓存值**，不要自己重算公式；否则验证的不是 Excel 的实际结果。

## 8. 交付前自检

- [ ] anydoc 前置已检测/安装/执行
- [ ] 每套报表的表头（单位/口径/期间/报表日）正确
- [ ] `recalc_verify.py` 全绿（0 DIFF / 0 MISSING；SKIP 项已逐条确认）
- [ ] 利润分配 4 行的倒轧值有交叉验证（如与利润分配预案比对）
- [ ] 存疑映射清单已写入说明 md，并口头汇报给用户

## 9. 配套资源

- [references/准备工作清单.md](references/准备工作清单.md)：开工前输入/依赖/参数核对清单（源财报、模板、样例、利润分配参数、EPS 股数口径）
- [references/勾稽清单与口径规则.md](references/勾稽清单与口径规则.md)：55 项勾稽表、期间口径矩阵、利润分配倒轧、存疑映射、模板识别规则
- [references/识别系统单页PDF.md](references/识别系统单页PDF.md)：银行自动识别系统的"识别友好"单页 PDF 版式与生成要点
- [references/example_config.json](references/example_config.json)：`fill_hx_template.py` 的 config 结构样例
- [references/default_checks.json](references/default_checks.json)：`recalc_verify.py` 默认 55 项检查表
- `scripts/`：`bootstrap_anydoc.py`（anydoc 前置）、`dump_template.py`、`hx_template.py`、`fill_hx_template.py`、`recalc_verify.py`
- `assets/`：空白 hx 模板底座 `报表-模板.xlsx`（见 [assets/README.md](assets/README.md)）
