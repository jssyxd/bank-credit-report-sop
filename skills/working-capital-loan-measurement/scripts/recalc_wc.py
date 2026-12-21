# -*- coding: utf-8 -*-
"""表1「借款人营运资金量及新增流动资金贷款额度估算」通用复算 + 带公式 xlsx 生成。

公式链与单元格布局严格沿用银行模板内嵌 Excel（空白模板 / 示例1 欣诺 / 示例2 中远海运 / 202511 移远报告四份样本逐字一致）：

    E5 =B3/((B5+C5)/2)   G5 =360/E5    存货周转次数/天数
    E6 =B2/((B6+C6)/2)   G6 =360/E6    应收账款
    E7 =B3/((B7+C7)/2)   G7 =360/E7    预付账款
    E8 =B3/((B8+C8)/2)   G8 =360/E8    应付账款
    E9 =B2/((B9+C9)/2)   G9 =360/E9    预收账款
    C16 =360/(G5+G6+G7-G8-G9)  F16 =C16*C12
    C17 =B4/B2
    C18 =B2*(1-C17)*(1+C11)/F16
    F18 =C18-F17-E4-C15

取数口径：
  B2/B3/B4  = 年度合并利润表：营业收入、营业成本、利润总额（元 ÷ 10000 = 万元）
  B5..C9    = 存货/应收账款/预付款项(预付账款)/应付账款/合同负债(预收账款) 的 年末 / 年初
  E2/E3     = 即期期末 流动资产合计 / 流动负债合计
  E4        = 即期 短期借款 + 一年内到期的非流动负债
  F17       = 借款人自有资金（三种口径见 --f17-mode；默认沿用上期填数）

用法示例：
  python recalc_wc.py --annual audit2025_合并.json --latest report2026Q3_合并.json \
      --out-dir out --name 移远通信202612 --growth 0.30 --adj 0.90 --f17-value 107.86 \
      --growth-note "2026年1-9月营收同比+33.13%，保守取30%" --adj-note "存货高企、经营现金流为负，审慎折让" \
      --yoy 0.3313
"""
import argparse
import json
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
W = 10000.0


def w(v):
    return float(v) / W


def r2(x):
    return round(x + 0.0, 2)


# 报表科目名候选（新准则/旧准则/模板叫法）
K = {
    "revenue": ["其中：营业收入", "营业收入", "一、营业收入"],
    "cost": ["其中：营业成本", "营业成本", "二、营业成本"],
    "ebt": ["四、利润总额（亏损总额以“－”号填列）", "四、利润总额（亏损总额以“-”号填列）", "利润总额"],
    "inventory": ["存货"],
    "ar": ["应收账款"],
    "prepay": ["预付款项", "预付账款"],
    "ap": ["应付账款"],
    "advance": ["合同负债", "预收款项", "预收账款"],
    "ca": ["流动资产合计"],
    "cl": ["流动负债合计"],
    "st_loan": ["短期借款"],
    "cur_ltd": ["一年内到期的非流动负债"],
    "equity": ["所有者权益（或股东权益）合计", "所有者权益合计", "股东权益合计"],
    "nca": ["非流动资产合计"],
    "lt_loan": ["长期借款"],
    "total_assets": ["资产总计", "资产总计（或资产合计）"],
    "total_liab": ["负债合计"],
    "non_cur_liab": ["非流动负债合计"],
    "parent_equity": ["归属于母公司所有者权益（或股东权益）合计", "归属于母公司所有者权益合计"],
    "minority": ["少数股东权益"],
    "total_lr": ["负债和所有者权益（或股东权益）总计", "负债和所有者权益总计"],
}


def pick(d, key, ctx=""):
    for name in K[key]:
        if name in d:
            return float(d[name])
    for name in K[key]:
        for k, v in d.items():
            if k.replace(" ", "").replace("　", "") == name.replace(" ", ""):
                return float(v)
    raise KeyError(f"[{ctx}] 找不到科目 {K[key]}；现有键: {list(d.keys())[:40]}")


def build(args):
    base = os.path.dirname(os.path.abspath(__file__))
    annual = json.load(open(args.annual, encoding="utf-8"))
    latest = json.load(open(args.latest, encoding="utf-8"))
    bs_c = annual["bs"]["current"]
    bs_o = annual["bs"]["opening"]
    is_c = annual["is"]["current"]
    lc = latest["bs"]["current"]

    B2 = w(pick(is_c, "revenue", "annual.is.current"))
    B3 = w(pick(is_c, "cost", "annual.is.current"))
    B4 = w(pick(is_c, "ebt", "annual.is.current"))
    B5, C5 = w(pick(bs_c, "inventory", "annual.bs.current")), w(pick(bs_o, "inventory", "annual.bs.opening"))
    B6, C6 = w(pick(bs_c, "ar", "annual.bs.current")), w(pick(bs_o, "ar", "annual.bs.opening"))
    B7, C7 = w(pick(bs_c, "prepay", "annual.bs.current")), w(pick(bs_o, "prepay", "annual.bs.opening"))
    B8, C8 = w(pick(bs_c, "ap", "annual.bs.current")), w(pick(bs_o, "ap", "annual.bs.opening"))
    B9, C9 = w(pick(bs_c, "advance", "annual.bs.current")), w(pick(bs_o, "advance", "annual.bs.opening"))

    E2 = w(pick(lc, "ca", "latest.bs.current"))
    E3 = w(pick(lc, "cl", "latest.bs.current"))
    E4a = w(pick(lc, "st_loan", "latest.bs.current"))
    E4b = w(pick(lc, "cur_ltd", "latest.bs.current"))
    E4 = r2(E4a + E4b)

    # F17 借款人自有资金
    if args.f17_mode == "equity":
        EQ = w(pick(lc, "equity", "latest.bs.current"))
        NCA = w(pick(lc, "nca", "latest.bs.current"))
        LTD = w(pick(lc, "lt_loan", "latest.bs.current"))
        F17 = r2(EQ - NCA + LTD)
    elif args.f17_mode == "zero":
        F17 = 0.0
    else:
        F17 = float(args.f17_value)

    C11, C12 = float(args.growth), float(args.adj)
    C13, C14, C15 = float(args.fixed_capex), float(args.non_op), float(args.other_funds)

    # ---- 公式链 ----
    E5 = B3 / ((B5 + C5) / 2); G5 = 360 / E5
    E6 = B2 / ((B6 + C6) / 2); G6 = 360 / E6
    E7 = B3 / ((B7 + C7) / 2); G7 = 360 / E7
    E8 = B3 / ((B8 + C8) / 2); G8 = 360 / E8
    E9 = B2 / ((B9 + C9) / 2); G9 = 360 / E9
    NET = G5 + G6 + G7 - G8 - G9
    C16 = 360 / NET
    F16 = C16 * C12
    C17 = B4 / B2
    C18 = B2 * (1 - C17) * (1 + C11) / F16
    F18 = C18 - F17 - E4 - C15

    # ---- 敏感性 ----
    sens = {}
    if C12:
        c18_adj1 = B2 * (1 - C17) * (1 + C11) / C16  # 调节系数回到 1.0
        sens["调节系数=1.00"] = (c18_adj1, c18_adj1 - F17 - E4 - C15)
    net_no_adv = G5 + G6 + G7 - G8
    if net_no_adv > 0:
        c16_na = 360 / net_no_adv
        c18_na = B2 * (1 - C17) * (1 + C11) / (c16_na * C12)
        sens["预收账款取0"] = (c18_na, c18_na - F17 - E4 - C15)
    if args.f17_mode != "equity":
        eq17 = r2(w(pick(lc, "equity", "latest.bs.current")) - w(pick(lc, "nca", "latest.bs.current")) + w(pick(lc, "lt_loan", "latest.bs.current")))
        sens[f"F17权益口径({eq17:.2f})"] = (C18, C18 - eq17 - E4 - C15)
    c18_g0 = B2 * (1 - C17) / F16
    sens["增长率=0"] = (c18_g0, c18_g0 - F17 - E4 - C15)
    d1pp = B2 * (1 - C17) / F16 * 0.01

    # ---- 勾稽校验 ----
    CH = []

    def chk(name, exp, act, tol=0.01):
        CH.append((name, exp, act, abs(exp - act) <= tol))

    for tag, bs in (("年报期末", bs_c), ("年报期初", bs_o)):
        ta = pick(bs, "total_assets")
        chk(f"{tag}: 资产总计 = 负债合计 + 所有者权益合计", ta, pick(bs, "total_liab") + pick(bs, "equity"), 1.0)
        chk(f"{tag}: 资产总计 = 流动资产合计 + 非流动资产合计", ta, pick(bs, "ca") + pick(bs, "nca"), 1.0)
        chk(f"{tag}: 负债合计 = 流动负债合计 + 非流动负债合计", pick(bs, "total_liab"), pick(bs, "cl") + pick(bs, "non_cur_liab"), 1.0)
    la = pick(lc, "total_assets")
    chk("即期: 资产总计 = 负债合计 + 所有者权益合计", la, pick(lc, "total_liab") + pick(lc, "equity"), 1.0)
    chk("即期: 资产总计 = 流动资产合计 + 非流动资产合计", la, pick(lc, "ca") + pick(lc, "nca"), 1.0)
    chk("即期: 负债合计 = 流动负债合计 + 非流动负债合计", pick(lc, "total_liab"), pick(lc, "cl") + pick(lc, "non_cur_liab"), 1.0)
    try:
        lo = latest["bs"]["opening"]
        diff = [k for k in set(bs_c) & set(lo) if abs(float(bs_c[k]) - float(lo[k])) > 0.5]
        chk(f"跨文件连续性: 即期报表期初 = 年报期末（比对 {len(set(bs_c) & set(lo))} 科目，不一致 {len(diff)}）", 0.0, float(len(diff)))
    except KeyError:
        pass
    for nm, Ec, Gc, num, avg in (("存货", E5, G5, B3, (B5 + C5) / 2), ("应收账款", E6, G6, B2, (B6 + C6) / 2),
                                 ("预付账款", E7, G7, B3, (B7 + C7) / 2), ("应付账款", E8, G8, B3, (B8 + C8) / 2),
                                 ("预收账款", E9, G9, B2, (B9 + C9) / 2)):
        chk(f"{nm} 周转次数回算 = 分子 ÷ 平均余额", Ec, num / avg, 1e-6)
        chk(f"{nm} 周转天数 = 360 ÷ 周转次数", Gc, 360 / Ec, 1e-6)
    chk("E4 = 短期借款 + 一年内到期的非流动负债", E4, r2(E4a + E4b))
    chk("C16 × 净营运资金周转天数 = 360", 360.0, C16 * NET, 1e-6)
    chk("F16 = C16 × 调节系数", F16, C16 * C12, 1e-6)
    chk("C17 = B4 / B2", C17, B4 / B2, 1e-9)
    chk("C18 = B2×(1−C17)×(1+C11)/F16", C18, B2 * (1 - C17) * (1 + C11) / F16, 1e-6)
    chk("F18 = C18 − F17 − E4 − C15", F18, C18 - F17 - E4 - C15, 1e-6)
    if args.yoy is not None:
        chk("参数依据: 预计增长率 C11 ≤ 最近一期营收同比增速", 1.0 if C11 <= args.yoy + 1e-9 else 0.0, 1.0)

    # ---- 写 xlsx ----
    import openpyxl
    from openpyxl.styles import Alignment, Border, Side, Font

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "表1 流动资金测算"
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold = Font(bold=True)
    rows = {
        "A1": "项目", "B1": "年末数", "C1": "年初数", "E1": "即期数",
        "A2": "营业收入", "B2": r2(B2), "A3": "营业成本", "B3": r2(B3), "A4": "利润总额", "B4": r2(B4),
        "D2": "流动资产", "E2": r2(E2), "D3": "流动负债", "E3": r2(E3),
        "D4": "现有流动资金贷款", "E4": "=%.2f+%.2f" % (E4a, E4b),
        "A5": "存货", "B5": r2(B5), "C5": r2(C5),
        "D5": "存货周转次数", "E5": "=B3/((B5+C5)/2)", "F5": "存货周转天数", "G5": "=360/E5",
        "A6": "应收账款", "B6": r2(B6), "C6": r2(C6),
        "D6": "应收账款周转次数", "E6": "=B2/((B6+C6)/2)", "F6": "应收账款周转天数", "G6": "=360/E6",
        "A7": "预付账款", "B7": r2(B7), "C7": r2(C7),
        "D7": "预付账款周转次数", "E7": "=B3/((B7+C7)/2)", "F7": "预付账款周转天数", "G7": "=360/E7",
        "A8": "应付账款", "B8": r2(B8), "C8": r2(C8),
        "D8": "应付账款周转次数", "E8": "=B3/((B8+C8)/2)", "F8": "应付账款周转天数", "G8": "=360/E8",
        "A9": "预收账款", "B9": r2(B9), "C9": r2(C9),
        "D9": "预收账款周转次数", "E9": "=B2/((B9+C9)/2)", "F9": "预收账款周转天数", "G9": "=360/E9",
        "D10": "取值理由",
        "A11": "预计销售收入增长率", "C11": C11,
        "A12": "调节系数取值", "C12": C12,
        "A13": "未来短期内固定资产计划支出", "C13": C13,
        "A14": "非经营性占用的流动资产", "C14": C14,
        "A15": "其他渠道提供的营运资金", "C15": C15,
        "A16": "营运资金周转次数", "C16": "=360/(G5+G6+G7-G8-G9)",
        "D16": "预计营运资金周转次数", "F16": "=C16*C12",
        "A17": "销售利润率", "C17": "=B4/B2",
        "D17": "借款人自有资金", "F17": F17,
        "A18": "授信期内预计营运资金需求量", "C18": "=B2*(1-C17)*(1+C11)/F16",
        "D18": "新增流动资金贷款需求量", "F18": "=C18-F17-E4-C15",
    }
    for k, v in rows.items():
        ws[k] = v
    for row in ws.iter_rows(min_row=1, max_row=18, min_col=1, max_col=7):
        for c in row:
            if c.value is not None:
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for k in ("A1", "B1", "C1", "E1", "D10"):
        ws[k].font = bold
    for k in ("C11",):
        ws[k].number_format = "0.00%"
    for k in ("E5", "G5", "E6", "G6", "E7", "G7", "E8", "G8", "E9", "G9", "C16", "F16", "C17"):
        ws[k].number_format = "0.00"
    for k in ("B2", "B3", "B4", "B5", "C5", "B6", "C6", "B7", "C7", "B8", "C8", "B9", "C9",
              "E2", "E3", "E4", "F17", "C18", "F18"):
        ws[k].number_format = "#,##0.00"
    for col, wd in (("A", 30), ("B", 16), ("C", 16), ("D", 26), ("E", 14), ("F", 14), ("G", 14)):
        ws.column_dimensions[col].width = wd

    ws2 = wb.create_sheet("取值说明")
    notes_rows = [
        ("项目", "取值 / 口径", "依据"),
        ("表样与公式", "单元格布局与公式链照抄模板内嵌 Sheet1", "由 scripts/extract_embedded_tables.py 从空白模板/样本提取核对"),
        ("单位", "万元（原始 JSON 为元，÷10,000）", "原始数据源"),
        ("营业收入 / 营业成本 / 利润总额", f"{r2(B2):,.2f} / {r2(B3):,.2f} / {r2(B4):,.2f}", f"年度利润表（{os.path.basename(args.annual)} is.current）"),
        ("年末数 / 年初数", "年报期末 / 年报期初（合并）", os.path.basename(args.annual)),
        ("预付账款 / 预收账款", "取「预付款项」/「合同负债」（无预收款项时）", "新收入准则下客户预收列「合同负债」"),
        ("现有流动资金贷款 E4", f"短期借款 {E4a:,.2f} + 一年内到期非流动负债 {E4b:,.2f} = {E4:,.2f}", os.path.basename(args.latest)),
        ("预计销售收入增长率 C11", f"{C11:.2%}", args.growth_note or "按最近一期营收同比保守取值"),
        ("调节系数 C12", f"{C12:.2f}", args.adj_note or "按行内规定/风险审慎取值"),
        ("固定资产计划支出 / 非经营性占用 / 其他渠道营运资金", f"{C13:.2f} / {C14:.2f} / {C15:.2f}", "如非 0 须逐项说明依据"),
        ("借款人自有资金 F17", f"{F17:,.2f}", args.f17_note or args.f17_mode),
        ("结论", f"C18 = {C18:,.2f} 万元；F18 = {F18:,.2f} 万元", "F18 = C18 − F17 − E4 − C15"),
    ]
    for r in notes_rows:
        ws2.append(list(r))
    for c in ws2[1]:
        c.font = bold
    for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row, max_col=3):
        for c in row:
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, wd in (("A", 34), ("B", 52), ("C", 70)):
        ws2.column_dimensions[col].width = wd

    ws3 = wb.create_sheet("勾稽校验")
    ws3.append(["校验项", "期望", "实际", "结论"])
    for nm, exp, act, ok in CH:
        ws3.append([nm, exp, act, "通过" if ok else "不通过"])
    for c in ws3[1]:
        c.font = bold
    for row in ws3.iter_rows(min_row=1, max_row=ws3.max_row, max_col=4):
        for c in row:
            c.border = border
    for col, wd in (("A", 58), ("B", 20), ("C", 20), ("D", 10)):
        ws3.column_dimensions[col].width = wd

    os.makedirs(args.out_dir, exist_ok=True)
    xlsx_path = os.path.join(args.out_dir, f"流动资金测算_{args.name}.xlsx")
    wb.save(xlsx_path)

    # ---- 写 md ----
    md = []
    md.append(f"# 表1 借款人营运资金量及新增流动资金贷款额度估算（{args.name}）\n")
    md.append(f"- 数据源：`{args.annual}`（年末/年初、年度利润表）；`{args.latest}`（即期数）")
    md.append("- 口径：合并报表；单位万元；公式链照抄模板内嵌 Excel。\n")
    md.append("## 一、测算结果（万元）\n")
    md.append("| 项目 | 年末数 | 年初数 | | 项目 | 即期数 |\n|---|---:|---:|---|---|---:|")
    md.append(f"| 营业收入 | {r2(B2):,.2f} | | | 流动资产 | {r2(E2):,.2f} |")
    md.append(f"| 营业成本 | {r2(B3):,.2f} | | | 流动负债 | {r2(E3):,.2f} |")
    md.append(f"| 利润总额 | {r2(B4):,.2f} | | | 现有流动资金贷款 | {E4:,.2f} |")
    md.append(f"| 存货 | {r2(B5):,.2f} | {r2(C5):,.2f} | | 存货周转次数 / 天数 | {E5:.4f} / {G5:.2f} |")
    md.append(f"| 应收账款 | {r2(B6):,.2f} | {r2(C6):,.2f} | | 应收账款周转次数 / 天数 | {E6:.4f} / {G6:.2f} |")
    md.append(f"| 预付账款 | {r2(B7):,.2f} | {r2(C7):,.2f} | | 预付账款周转次数 / 天数 | {E7:.4f} / {G7:.2f} |")
    md.append(f"| 应付账款 | {r2(B8):,.2f} | {r2(C8):,.2f} | | 应付账款周转次数 / 天数 | {E8:.4f} / {G8:.2f} |")
    md.append(f"| 预收账款 | {r2(B9):,.2f} | {r2(C9):,.2f} | | 预收账款周转次数 / 天数 | {E9:.4f} / {G9:.2f} |\n")
    md.append(f"- 净营运资金周转天数 = 41.99 → {NET:.2f} 天；C16 营运资金周转次数 = {C16:.4f}；F16 = C16×{C12:.2f} = {F16:.4f}")
    md.append(f"- 销售利润率 C17 = {C17:.4%}；借款人自有资金 F17 = {F17:,.2f}")
    md.append(f"- **授信期内预计营运资金需求量 C18 = {C18:,.2f} 万元**")
    md.append(f"- **新增流动资金贷款需求量 F18 = {F18:,.2f} 万元**\n")
    md.append("## 二、公式链\n")
    md.append("```")
    md.append(f"G5..G9 = {G5:.2f} / {G6:.2f} / {G7:.2f} / {G8:.2f} / {G9:.2f} 天")
    md.append(f"C16 = 360 / ({G5:.4f}+{G6:.4f}+{G7:.4f}−{G8:.4f}−{G9:.4f}) = {C16:.4f}")
    md.append(f"F16 = C16 × C12 = {C16:.4f} × {C12:.2f} = {F16:.4f}")
    md.append(f"C17 = B4 / B2 = {B4:,.2f} / {B2:,.2f} = {C17:.6%}")
    md.append(f"C18 = B2 × (1 − C17) × (1 + C11) / F16 = {C18:,.2f}")
    md.append(f"F18 = C18 − F17 − E4 − C15 = {C18:,.2f} − {F17:,.2f} − {E4:,.2f} − {C15:,.2f} = {F18:,.2f}")
    md.append("```\n")
    md.append("## 三、敏感性\n")
    md.append("| 情景 | C18（万元） | F18（万元） |\n|---|---:|---:|")
    for k, (c18v, f18v) in sens.items():
        md.append(f"| {k} | {c18v:,.2f} | {f18v:,.2f} |")
    md.append(f"\n- 预计增长率每 ±1 个百分点，C18 ±{d1pp:,.2f} 万元\n")
    md.append("## 四、勾稽校验\n")
    bad = [c for c in CH if not c[3]]
    md.append(f"- 共 {len(CH)} 项，通过 {len(CH) - len(bad)} 项，失败 {len(bad)} 项")
    for nm, exp, act, ok in CH:
        if not ok:
            md.append(f"  - ❌ {nm}: 期望 {exp} / 实际 {act}")
    md_path = os.path.join(args.out_dir, f"流动资金测算说明_{args.name}.md")
    open(md_path, "w", encoding="utf-8").write("\n".join(md) + "\n")

    print(f"C18 营运资金需求量 = {C18:,.2f} 万元 | F18 新增流贷需求 = {F18:,.2f} 万元")
    print(f"C16={C16:.6f} F16={F16:.6f} C17={C17:.6%} E4={E4:,.2f} F17={F17:,.2f}")
    print(f"敏感性: " + "; ".join(f"{k}: C18={v[0]:,.2f} F18={v[1]:,.2f}" for k, v in sens.items()))
    print(f"勾稽 {len(CH)} 项，失败 {len(bad)} 项")
    print(f"输出: {xlsx_path} | {md_path}")
    if bad:
        sys.exit(1)


def main():
    ap = argparse.ArgumentParser(description="表1 流动资金测算复算 + 带公式 xlsx 生成")
    ap.add_argument("--annual", required=True, help="年报 JSON（含 bs.current/opening、is.current）")
    ap.add_argument("--latest", required=True, help="最新一期报表 JSON（含 bs.current）")
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--name", default="客户202612")
    ap.add_argument("--growth", type=float, default=0.0, help="C11 预计销售收入增长率")
    ap.add_argument("--adj", type=float, default=1.0, help="C12 调节系数")
    ap.add_argument("--fixed-capex", type=float, default=0.0)
    ap.add_argument("--non-op", type=float, default=0.0)
    ap.add_argument("--other-funds", type=float, default=0.0)
    ap.add_argument("--f17-mode", choices=["value", "equity", "zero"], default="value")
    ap.add_argument("--f17-value", type=float, default=0.0)
    ap.add_argument("--growth-note", default="")
    ap.add_argument("--adj-note", default="")
    ap.add_argument("--f17-note", default="")
    ap.add_argument("--yoy", type=float, default=None, help="最近一期营业收入同比增速（用于校验 C11 不高于实际）")
    args = ap.parse_args()
    build(args)


if __name__ == "__main__":
    main()
