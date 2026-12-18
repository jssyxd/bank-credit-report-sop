# 银行公司授信报告与续授信更新工作流

本仓库用于沉淀和复用银行公司业务授信调查报告编写、年度更新、续授信重报、新模板誊抄与独立审计的标准化工作流。

> 隐私提示：仓库包含来自真实工作窗口的会话记录与客户/银行项目案例痕迹，**请保持仓库为 Private**。对外分享前先脱敏会话、客户名、财务数据和内部资料。

## 仓库内容

```text
.
├─ README.md
├─ SOP/
│  ├─ WORKFLOW_SOP.md          # 标准作业流程(SOP)
│  ├─ AGENT_PROMPTS.md         # 主 Agent/检索/财务/审计角色提示词模板
│  └─ SESSION_INSIGHTS.md      # 本窗口多会话中可复用的推进与改进
├─ skills/
│  ├─ credit-report-update/    # 授信报告编写/更新总流程 Skill
│  ├─ credit-report-audit/     # 授信报告独立审计 Skill
│  ├─ hx-financial-statements/ # 各类财报 -> hx 信贷系统报表模板 Skill
│  └─ financial-service-plan/  # 金融服务方案 + 综合金融服务方案审议表 Skill
├─ dist/
│  ├─ credit-report-update.skill
│  ├─ credit-report-audit.skill
│  ├─ hx-financial-statements.skill
│  └─ financial-service-plan.skill
└─ sessions/
   ├─ INDEX.md                 # 会话清单与主题
   └─ raw/*.jsonl              # 本 herdr 窗口的 23 个会话原始记录(已扫描敏感凭证模式)
```

## 快速开始

### 1. 安装/启用 Skills

将 `skills/` 下的目录复制到你的 agent skills 目录(例如 `~/.omp/agent/skills/`)，或导入 `dist/` 下的 `.skill` 包。

必须提前准备或确认安装的 Skills：

- `credit-report-update`：本仓库主流程 Skill
- `credit-report-audit`：独立审计 Skill
- `hx-financial-statements`：hx 版本财务报表转换与勾稽 Skill（含开工前准备清单、55 项勾稽表、识别系统单页 PDF 版式）
- `financial-service-plan`：金融服务方案正文版 + 综合金融服务方案审议表预填 Skill（含体例规范、口径红线、待决策清单与自检脚本）
- `convert-documents-to-markdown` + `anydoc`：各类文档(Word/Excel/PPT/PDF)转 Markdown
- `extract-financial-statements`：PDF 三表提取与恒等式校验
- `build-financial-summary-xlsx`：合并/本部财务简表生成
- `docx`、`xlsx`、`pdf`：Word/Excel/PDF 处理
- `humanizer`：报告语言去 AI 痕迹
- `agent-reach`（https://github.com/Panniantong/Agent-Reach）：公开信息检索路由
- `herdr` / `herdr-parallel-ocr-team`：Herdr 环境下的并行 OCR/审计编排
- 可选：`write-credit-financial-analysis`、`analyze-bank-statements`、`daisy-financial-research`、`audit-xls`、`skill-creator`

### 2. 开工先检查环境

```bash
python skills/credit-report-update/scripts/check_environment.py --json
```

若使用 `hx-financial-statements`，先运行其 anydoc 前置检测脚本(按官方 README 安装 https://github.com/firecrawl/anydoc )：

```bash
python skills/hx-financial-statements/scripts/bootstrap_anydoc.py --help
```

### 3. 阅读 SOP 并执行

- 主流程：`SOP/WORKFLOW_SOP.md`
- 角色提示词：`SOP/AGENT_PROMPTS.md`
- 审计标准：`skills/credit-report-audit/SKILL.md` 与 `references/audit_checklist.md`

### 4. 撰写金融服务方案 / 审议表

```bash
# 1) 按体例起草正文版与审议表版（字段、章节、口径见 skill 的 references）
# 2) 自检：禁用表述、半角标点、简表变化率复算、同业表留空、口径标注、章节完整性、占位符登记
python skills/financial-service-plan/scripts/check_plan.py 方案.md --decisions 待决策清单.md
```

配套交付：正文版 docx/pdf/md、审议表版 docx/pdf/md、待决策清单、审议表字段填写指引。

## 核心原则

1. **官方原始披露优先**：交易所公告、巨潮资讯、年报/季报/审计报告、募集说明书、工商/司法/政府平台优先；财经平台只做交叉验证。
2. **合并与本部严格区分**：不得把合并数填进母公司本部栏，不得把 Q3 合并报表假装成母公司报表。
3. **三年一期滚动更新**：每次编撰按当前时点舍弃最远一年、补入最新年度和最新一期的公开报表。
4. **数字可复算、证据可溯源**：每个数字保留来源文件/公告号/页码/日期；公开拿不到的私密数据列为待补充/待验证，不编造。
5. **模板克隆而非重造**：先学习空白模板与 1-2 份完成样本，再基于模板克隆标题、表头、表格、页眉页脚与页面设置。
6. **双 Agent 独立审计**：版式审计 + 内容/数据审计，审计角色只读、可拒绝、必须回退修复 P0/P1。
7. **样本不是预训练**：模板与样本只作为版式/口径 few-shot 参考和更新基线，不做模型微调。

## 相关外部工具

- Agent-Reach: https://github.com/Panniantong/Agent-Reach
- anydoc: https://github.com/firecrawl/anydoc

## 许可与使用边界

本仓库用于内部流程复用与方法沉淀；不构成对任何具体授信项目的审批意见。历史会话中的具体客户数据、银行模板与财务数字仅作案例记录，使用前请重新核实并遵守数据合规要求。
