# hx 版本财务报表空白模板（`报表-模板.xlsx`）

本目录存放华夏银行授信系统"hx 版本"财务报表的**空白模板底座**，供每轮续授信/年度更新时直接复用。

> **产权与隐私**：模板为银行授信系统版式（科目编码 + 合计勾稽公式），仓库保持 Private；对外分享前先脱敏。

## 这是什么

一张**只含结构、不含任何数值**的空白模板：

- 3 个页签：`资产负债表`(66 行)、`利润表`(43 行)、`现金流量表`(65 行)；
- **243 个科目编码**单元格（`ZCFZ` 资产负债 / `SY` 利润及利润分配 / `XJ` 现金流 / 另有 `CF`/`ANNEX`/`BS`）；
- **59 个公式格**（各段合计/勾稽公式，禁止覆盖）；
- **0 个数值**——输入格全部为空，等本轮数据填入。

## 列布局（照此取数/填格）

| 页签 | 科目名列 | 科目编码列 | 数值列 |
|---|---|---|---|
| 资产负债表 | 左 A / 右 E | 左 B / 右 F | C,D（年末/年初）\| G,H |
| 利润表 | 左 B / 右 F | 左 C / 右 G | D,E（本年/上年）\| H,I |
| 现金流量表 | B | B（编码与名称同区） | C（金额，单列） |

- 表头行：`科目编码` 文字行（不匹配编码正则，脚本会自动过滤，不误当数据行）。
- 公式格（合计行）：如资产负债表 `C33` 流动资产合计、`C66` 资产合计、`G49` 负债合计、`G63` 归母权益、`G66` 负债和权益总计；利润表 `D6/D12/D40`、`H6/H8/H11/H16/H18/H38/H39`；现金流量表 `C19/C30/C31/C38/C44/C45/C52/C57/C58/C62/C65`。

## 怎么用（每轮"从分离切片审计报告提取科目 → 汇集 → 填模板"）

1. **摸结构**（换模板/首次必跑）：
   ```bash
   python skills/hx-financial-statements/scripts/dump_template.py assets/报表-模板.xlsx --codes
   ```
2. **从分离切片审计报告取科目**：把各切片（合并/母公司 × 年报/半年报/季报）源报表提取出的科目名 → 映射到模板科目编码，汇总成标准 JSON（`mapped.json`，值 `[科目名, 本期数, 上期数]`）。参见 `../references/准备工作清单.md` §1.1 的取数契约。
3. **填空白模板**（只写输入格，公式不动，模板有源表无的科目写 0）：
   ```bash
   python skills/hx-financial-statements/scripts/fill_hx_template.py \
     --template assets/报表-模板.xlsx --data mapped.json --config sets.json --outdir out/
   ```
4. **Excel COM 重算 + 勾稽**（0 DIFF / 0 MISSING）：
   ```bash
   python skills/hx-financial-statements/scripts/recalc_verify.py \
     --data mapped.json --config sets.json --dir out/
   ```

完整流程、倒轧/勾稽/重算细节见 `../SKILL.md` 与 `../references/`。
