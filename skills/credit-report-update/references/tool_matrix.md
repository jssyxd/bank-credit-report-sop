# 工具、Skills 与环境矩阵

## 1. 开工环境检查

```bash
python scripts/check_environment.py --json
```

检查输出字段：

- `python`：版本 >= 3.10
- `modules`：`fitz`(PyMuPDF)、`docx`、`openpyxl`、`xlrd`、`olefile`、`win32com`、`rapidocr_onnxruntime`
- `commands`：`herdr`、`agent-reach`、`curl`、`anydoc`、`pandoc`、`soffice`
- `env`：`HERDR_ENV`
- `skills`：在 `~/.omp/agent/skills/<name>/SKILL.md` 或工作区 `skills/<name>/SKILL.md` 查找必需/可选 Skill

安装参考（按实际 Python 环境执行，不要重复安装已有包）：

```bash
python -m pip install pymupdf python-docx openpyxl xlrd olefile rapidocr-onnxruntime
# Windows + Office 环境检查 win32com 是否可用；无 Word 时安装/使用 LibreOffice headless
# HERDR_ENV=1 时才使用 herdr；否则用 task 子 Agent 并行
```

## 2. 必需/可选 Skills 对照

| Skill | 必需性 | 使用阶段 | 用途 | 缺失降级 |
|---|---|---|---|---|
| `convert-documents-to-markdown` | 必需 | S1/S2/S3 | 文档转 Markdown，了解结构与表格 | Word COM / LibreOffice + python-docx 直接解析 |
| `extract-financial-statements` | 必需 | S4 | PDF 三表提取 JSON、恒等式校验 | PyMuPDF + 自写 OCR/坐标解析，并保留 notes |
| `build-financial-summary-xlsx` | 必需 | S4 | 生成合并/本部财务简表 | openpyxl 按行定义重建，逐格复核 |
| `docx` / `xlsx` / `pdf` | 必需 | S1/S4/S7 | 文档/表格/版面处理 | `docx-author`/`xlsx-author` 或 python-docx/openpyxl/PyMuPDF |
| `humanizer` | 推荐 | S6/S7 | 最终文字润色、去 AI 腔 | 人工按“事实—依据—结论”重写 |
| `agent-reach` | 推荐 | S3 | 平台检索路由 | `web_search` + `curl` + Jina Reader |
| `herdr`、`herdr-parallel-ocr-team` | 条件必需 | S3/S4/S8 | 并行 OCR、多 Agent 审计 pane | `task` 子 Agents 或脚本并行；OCR 用 rapidocr |
| `credit-report-audit` | 必需 | S8/S9 | 独立审计与扫描 | 人工双角色审计 + 本包扫描清单 |
| `write-credit-financial-analysis` | 可选 | S4/S6 | 财务分析正文与指标表体例 | 自行按报告章节体例写 |
| `analyze-bank-statements` | 可选 | S3/S4 | 企业流水/银行流水分析 | 仅财务报告分析时不使用 |
| `daisy-financial-research` | 可选 | S3/S5 | 股票/行业深度研究与行情 | 仅取公开行情/研报摘要并标注来源 |
| `audit-xls` | 可选 | S4/S7 | Excel 公式/勾稽审计 | 自写 openpyxl 复核脚本 |

## 3. 按阶段的调用矩阵

| 阶段 | 主要动作 | 工具/Skill | 典型次数 | 产物 |
|---|---|---|---:|---|
| S0 | 环境检查、Skill 清单、材料冻结 | `check_environment.py`、`freeze_materials.py`、`bash` | 各 1；bash 3–6 | 环境报告、`_freeze/manifest.json` |
| S1 | 模板/样本转换与结构提取 | Word COM/LibreOffice、`python-docx`、PyMuPDF、渲染图 | 转换 3–5；解析 3–5；目检 3–8 页 | 模板版式规范、样本对照表 |
| S2 | 上期报告解析与字段映射 | `convert-documents-to-markdown`、docx 解析 | 1–2 | 更新映射总表、缺口清单 |
| S3 | 公开资料检索/下载/留痕 | `web_search`、`agent-reach`、`curl`、子 Agent/pane | 搜索 10–25；渠道 3–10；子 Agent 4–6 | 证据卡、文件清单、metadata |
| S4 | 三表提取、简表生成、勾稽 | `extract-financial-statements`、`build-financial-summary-xlsx`、openpyxl | 4–8 次提取；简表 1–2；校验 2–4 | 三表 JSON、合并/本部简表、校验报告 |
| S5 | 事实更新与交叉验证 | `web_search`、`read`、检索脚本 | 5–15 | 研究底稿、来源冲突裁决记录 |
| S6 | 修订标注版 | python-docx/Word COM、`humanizer` | 1–2 构建；润色 1 | 修订版 Word/PDF |
| S7 | 新模板干净版 | python-docx 模板克隆、Word COM、PyMuPDF | 构建 3–8 轮；导出 2–4；目检 10–25 页 | 干净版 Word/PDF、模板规范实现 |
| S8 | 双 Agent 独立审计 | 2+ 个 `herdr`/`task` Agent + `credit-report-audit` + `scan_docx.py` | 至少 2 Agent；2 份报告；修复 1–3 轮 | 版式审计报告、内容审计报告、修复记录 |
| S9 | 终检交付归档 | `scan_docx.py`、PyMuPDF、清单脚本 | 1–2 | 最终 Word/PDF、审计/缺口/来源清单 |

次数为常规项目预算；报告页数、扫描件数量、OCR 文件数和模板复杂程度上升时按比例增加。**不得为了凑次数重复读取相同文件。**

## 4. 文档处理工具链

### `.doc` / `.docx` / PDF 转换

1. `.doc` → `.docx`：Word COM（仅 Windows，`ReadOnly=True`，输出到工作目录）；无 Word 用 LibreOffice `soffice --headless --convert-to docx`。
2. `.docx` 文本/表格：python-docx 遍历 body 的 `p` 与 `tbl`，保留段落/表格顺序；不要只读 `doc.paragraphs` 而漏表。
3. PDF 文本层：PyMuPDF `page.get_text()`；扫描页用 RapidOCR；只有扫描页才占用 OCR 并行资源。
4. 视觉校验：PyMuPDF `get_pixmap(dpi=70–100)` 渲染关键页，检查表头、跨页、单元格截断、图片与签字页。

### 财务 Excel

- 读取旧 `.xls` 用 `xlrd`；新 `.xlsx` 用 `openpyxl`。
- 生成前先读模板现有值与格式；不得用 Python 覆盖样式。
- 金额统一到万元：`round(元/10000, 2)`；变化率 `(本期-上期)/abs(上期)`；零值/缺失语义按范例约定。
- 运行独立复核脚本逐格比对 JSON/Excel/Docx 表格。

### Word 模板生成

- 模板克隆优先于新建：复制空白模板的 `styles.xml`、section、页眉页脚、表格边框。
- 表格：设置 `tblHeader`（跨页重复）、`gridSpan`（多级表头合并）、`cantSplit`（短行防拆分；超长行允许拆分）、`keep_with_next`（表头与首行数据）、列宽总和匹配版心。
- 避免“标题 + 表头孤悬页底”：表头行 keepNext，必要时在表格前控制分页。
- 正文：按模板字体（如仿宋）、字号、固定行距、首行缩进；单位行右对齐；全半角括号保持一致。
- 导出后必须检查 PDF 而不是只看 docx XML。

## 5. 并行与审计编排

- `HERDR_ENV=1` 且存在 herdr：用 pane 分派检索/OCR/审计；每个 pane 给完整文件路径、输出路径、共享契约，避免依赖主 Agent 上下文。
- 无 herdr：用 `task` 启动独立子 Agent；任务切片包括监管披露、行业研报、工商司法风险、官网/新闻/招投标；审计至少 2 个只读 Agent（版式 + 内容）。
- 审计 Agent 输入：报告 docx、模板、样本、正式版基准、源报告/JSON；要求只读、输出带 P0/P1/P2 的 Markdown 审计报告。
- 修复后重跑扫描/导出；主 Agent 对修复结果负责，不能把审计报告直接当“已完成”。

## 6. 失败与降级规则

| 失败 | 处理 |
|---|---|
| 无 Word COM | LibreOffice headless 或 python-docx 直接解析/生成，PDF 用 LibreOffice 导出 |
| 无网络/站点 403 | 切换官网公告页面/交易所/巨潮 API/Jina Reader；仍失败记录“未取得”并进入缺口清单 |
| PDF 无文字层 | RapidOCR 或 herdr-parallel-ocr-team，仅对扫描页启用；OCR 后仍不可靠的项写入 notes.unresolved |
| 无模板样本 | 停止版式制作，向用户索取空白模板+至少1份同类型完成样本 |
| 公开数据与旧报告冲突 | 保留旧值与新值差异，按来源优先级裁决并记录；无法裁决标“待验证” |
| Agent 超时/输出空 | 缩小切片重派，不无限等待；主 Agent 保留任务状态与已有文件 |
