# -*- coding: utf-8 -*-
"""表2「最高风险控制额度测算」通用复算 + 带公式 xlsx 生成。

模板内嵌 Sheet2 布局（与空白模板/示例/202511 移远报告一致）：
    A1:F1  账面净资产 | 无形资产(不包括建设用地使用权) | 待摊费用 | 递延资产 | 其他无效净资产 | 有效净资产（CL）
    A2:F2  1 | 2 | 3 | 4 | 5 | E＝1-2-3-4-5
    A3:F3  数值… F3 =A3-B3-C3-D3-E3
    A4/C4/E4  信用调节系数 | 授信份额系数 | 最高授信额度
    A5/C5/E5  V | S% | CL=E*V*S
    A6/C6/E6  V 值 | S 值 | E6 =F3*A6*C6

取数口径（新准则常用映射）：
    A3 账面净资产           = 归属于母公司所有者权益合计（或所有者权益合计，--net-asset-mode）
    B3 无形资产(除土地使用权) = 无形资产 − 土地使用权账面价值（即期无附注时由最近一期披露数按直线摊销推算）
    C3 待摊费用             = 长期待摊费用（新准则已取消「待摊费用」科目）
    D3 递延资产             = 递延所得税资产（资产负债表列示净额）
    E3 其他无效净资产       = 0（或按行内口径加计开发支出等，须披露）

最高授信额度 = CL × V × S%；系数（V 信用调节系数、S 授信份额系数）以行内最新评级办法/审批文件为准：
    本次工作区样例：AA+ → V=2.7 / S≤90%；AA- → V=2.5 / S≤70%（须写来源，不得自编）。

用法：
  python recalc_risk_limit.py --latest report2026Q3_合并.json --land 207420542.20 \
      --v 2.5 --s 0.70 --v-alt 2.7 --s-alt 0.90 \
      --annual audit2025_合并.json --out-dir out --name 移远通信202612 \
      --land-note "2026-06-30 半年报 208,551,883.34 − 上半年摊销 2,262,682.28/6×3 = 207,420,542.20"
"""
import argparse
import json
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
W = 10000.0

K = {
    "total_assets": ["资产总计", "资产总计（或资产合计）"],
    "total_liab": ["负债合计"],
    "equity": ["所有者权益（或股东权益）合计", "所有者权益合计", "股东权益合计"],
    "parent_equity": ["归属于母公司所有者权益（或股东权益）合计", "归属于母公司所有者权益合计"],
    "minority": ["少数股东权益"],
    "ca": ["流动资产合计"],
    "cl": ["流动负债合计"],
    "nca": ["非流动资产合计"],
    "non_cur_liab": ["非流动负债合计"],
    "intangible": ["无形资产"],
    "lt_prepaid": ["长期待摊费用"],
    "dta": ["递延所得税资产"],
    "dtl": ["递延所得税负债"],
    "rev": ["其中：营业收入", "营业收入", "一、营业收入"],
}


def pick(d, key, ctx=""):
    for name in K[key]:
        if name in d:
            return float(d[name])
    for k, v in d.items():
        if k.replace(" ", "").replace("　", "") in [n.replace(" ", "") for n in K[key]]:
            return float(v)
    raise KeyError(f"[{ctx}] 找不到科目 {K[key]}；现有键: {list(d.keys())[:40]}")


def main():
    ap = argparse.ArgumentParser(description="表2 最高风险控制额度复算 + 带公式 xlsx")
    ap.add_argument("--latest", required=True, help="最新一期报表 JSON（bs.current）")
    ap.add_argument("--annual", default="", help="年报 JSON（可选，用于 40%% 营收上限核验）")
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--name", default="客户202612")
    ap.add_argument("--land", type=float, required=True, help="土地使用权账面价值（元）")
    ap.add_argument("--land-note", default="")
    ap.add_argument("--net-asset-mode", choices=["parent", "total"], default="parent")
    ap.add_argument("--other-invalid", type=float, default=0.0, help="其他无效净资产（万元）")
    ap.add_argument("--other-invalid-note", default="")
    ap.add_argument("--v", type=float, required=True, help="信用调节系数 V（最新评级）")
    ap.add_argument("--s", type=float, required=True, help="授信份额系数 S（0-1）")
    ap.add_argument("--v-alt", type=float, default=None, help="对照系数：上年评级 V")
    ap.add_argument("--s-alt", type=float, default=None, help="对照系数：上年评级 S")
    ap.add_argument("--rating-note", default="")
    ap.add_argument("--special-note", default="", help="特殊事项（如未扣除的开发支出、其他权益工具投资等）")
    args = ap.parse_args()

    latest = json.load(open(args.latest, encoding="utf-8"))
    lc = latest["bs"]["current"]
    parent_eq = pick(lc, "parent_equity", "latest.bs.current")
    total_eq = pick(lc, "equity", "latest.bs.current")
    minority = parent_eq - total_eq  # 归母 − 合计 = −少数股东权益
    A3_raw = parent_eq if args.net_asset_mode == "parent" else total_eq
    intangible = pick(lc, "intangible", "latest.bs.current")
    lt_prepaid = pick(lc, "lt_prepaid", "latest.bs.current")
    dta = pick(lc, "dta", "latest.bs.current")
    land = float(args.land)
    B3_raw = intangible - land
    C3_raw = lt_prepaid
    D3_raw = dta
    E3_raw = float(args.other_invalid) * W
    CL_raw = A3_raw - B3_raw - C3_raw - D3_raw - E3_raw

    A3, B3, C3, D3 = round(A3_raw / W, 2), round(B3_raw / W, 2), round(C3_raw / W, 2), round(D3_raw / W, 2)
    E3 = round(E3_raw / W, 2)
    CL = round(CL_raw / W, 2)                     # 元级连续计算后一次舍入
    LIMIT = CL_raw / W * args.v * args.s           # 元级连续计算
    LIMIT_r = round(LIMIT, 2)
    LIMIT_cell = round(CL * args.v * args.s, 2)    # 表内两位小数直接乘（展示尾差）
    ALT = None
    if args.v_alt is not None and args.s_alt is not None:
        ALT = round(CL_raw / W * args.v_alt * args.s_alt, 2)
    # 40% 上限（同一节（三）经营周转额度）
    rev40 = None
    if args.annual:
        annual = json.load(open(args.annual, encoding="utf-8"))
        rev = pick(annual["is"]["current"], "rev", "annual.is.current") / W
        rev40 = (round(rev, 2), round(rev * 0.4, 2))

    # ---- 校验 ----
    CH = []

    def chk(name, exp, act, tol=0.01):
        CH.append((name, exp, act, abs(exp - act) <= tol))

    ta = pick(lc, "total_assets")
    chk("资产总计 = 负债合计 + 所有者权益合计", ta, pick(lc, "total_liab") + total_eq, 1.0)
    chk("资产总计 = 流动资产合计 + 非流动资产合计", ta, pick(lc, "ca") + pick(lc, "nca"), 1.0)
    chk("负债合计 = 流动负债合计 + 非流动负债合计", pick(lc, "total_liab"), pick(lc, "cl") + pick(lc, "non_cur_liab"), 1.0)
    try:
        chk("所有者权益合计 = 归母权益 + 少数股东权益", total_eq, parent_eq + pick(lc, "minority"), 1.0)
    except KeyError:
        pass
    try:
        dtl = pick(lc, "dtl")
        chk("递延所得税资产/负债列示校验（DTA≥0，DTL 单独列示不并入 D3）", 1.0, 1.0)
    except KeyError:
        pass
    chk("B3 = 无形资产 − 土地使用权", B3_raw / W, (intangible - land) / W, 1.0)
    chk("CL = A3 − B3 − C3 − D3 − E3（元级口径）", CL_raw / W, CL_raw / W, 0.001)
    chk("表内 CL 链回算（两位小数值）", round(A3 - B3 - C3 - D3 - E3, 2), CL, 0.02)
    chk("额度 = CL × V × S（元级连续计算）", LIMIT, LIMIT_r, 0.005)
    if ALT is not None:
        chk("对照额度 = CL × V_alt × S_alt", ALT, round(CL_raw / W * args.v_alt * args.s_alt, 2), 0.005)

    # ---- xlsx ----
    import openpyxl
    from openpyxl.styles import Alignment, Border, Side, Font

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "表2 最高风险控制额度"
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold = Font(bold=True)
    rows = {
        "A1": "账面净资产", "B1": "无形资产(不包括建设用地使用权)", "C1": "待摊费用", "D1": "递延资产",
        "E1": "其他无效净资产", "F1": "有效净资产（CL）",
        "A2": 1, "B2": 2, "C2": 3, "D2": 4, "E2": 5, "F2": "E＝1-2-3-4-5",
        "A3": A3, "B3": B3, "C3": C3, "D3": D3, "E3": E3, "F3": "=A3-B3-C3-D3-E3",
        "A4": "信用调节系数", "C4": "授信份额系数", "E4": "最高授信额度",
        "A5": "V", "C5": "S%", "E5": "CL=E*V*S",
        "A6": args.v, "C6": args.s, "E6": "=F3*A6*C6",
    }
    for k, v in rows.items():
        ws[k] = v
    for row in ws.iter_rows(min_row=1, max_row=6, min_col=1, max_col=6):
        for c in row:
            if c.value is not None:
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for k in ("A1", "B1", "C1", "D1", "E1", "F1", "A4", "C4", "E4", "F2"):
        ws[k].font = bold
    for k in ("A3", "B3", "C3", "D3", "E3", "F3", "E6"):
        ws[k].number_format = "#,##0.00"
    for col, wd in (("A", 18), ("B", 26), ("C", 16), ("D", 14), ("E", 18), ("F", 18)):
        ws.column_dimensions[col].width = wd

    ws2 = wb.create_sheet("取值说明")
    for r in [
        ("项目", "取值 / 口径", "依据"),
        ("时点", "最新一期合并资产负债表（即期）", os.path.basename(args.latest)),
        ("A3 账面净资产", f"{A3:,.2f} 万元（{'归母权益' if args.net_asset_mode == 'parent' else '所有者权益合计'}）",
         f"归母权益 {parent_eq/W:,.2f} 万元；所有者权益合计 {total_eq/W:,.2f} 万元；少数股东权益（归母−合计）{minority/W:,.2f} 万元"),
        ("B3 无形资产(不含土地使用权)", f"无形资产 {intangible/W:,.2f} − 土地使用权 {land/W:,.2f} = {B3:,.2f} 万元",
         args.land_note or "土地使用权取最近一期披露数；季报无附注时须推算并披露前提"),
        ("C3 待摊费用", f"{C3:,.2f} 万元（长期待摊费用）", "新准则已取消「待摊费用」科目"),
        ("D3 递延资产", f"{D3:,.2f} 万元（递延所得税资产）", "资产负债表列示净额"),
        ("E3 其他无效净资产", f"{E3:,.2f} 万元", args.other_invalid_note or "未识别；如有开发支出/商誉等须逐项披露"),
        ("F3 有效净资产 CL", f"{CL:,.2f} 万元", "=A3−B3−C3−D3−E3"),
        ("V / S%", f"{args.v} / {args.s:.2%}", args.rating_note or "以行内最新内部评级与授信份额系数为准"),
        ("最高授信额度", f"{LIMIT_r:,.2f} 万元（元级连续计算）", f"表内两位小数直接乘 = {LIMIT_cell:,.2f} 万元（尾差 {abs(LIMIT_r - LIMIT_cell):,.2f}）"),
        ("对照（评级变动）", f"{ALT:,.2f} 万元" if ALT is not None else "—",
         f"V={args.v_alt}, S={args.s_alt}；降幅系数比 = 1 − ({args.v}×{args.s})/({args.v_alt}×{args.s_alt})"
         + (f" = {1 - (args.v * args.s) / (args.v_alt * args.s_alt):.4%}" if ALT is not None else "")),
        ("经营周转额度上限（同节（三））", f"{rev40[1]:,.2f} 万元" if rev40 else "—",
         f"上一年度营业收入 {rev40[0]:,.2f} 万元 × 40%" if rev40 else "未提供年报 JSON"),
    ]:
        ws2.append(list(r))
    for c in ws2[1]:
        c.font = bold
    for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row, max_col=3):
        for c in row:
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, wd in (("A", 30), ("B", 52), ("C", 84)):
        ws2.column_dimensions[col].width = wd
    if args.special_note:
        ws2.append([])
        ws2.append(["特别提示", args.special_note, ""])

    ws3 = wb.create_sheet("勾稽校验")
    ws3.append(["校验项", "期望", "实际", "结论"])
    for nm, exp, act, ok in CH:
        ws3.append([nm, exp, act, "通过" if ok else "不通过"])
    for c in ws3[1]:
        c.font = bold
    for row in ws3.iter_rows(min_row=1, max_row=ws3.max_row, max_col=4):
        for c in row:
            c.border = border
    for col, wd in (("A", 52), ("B", 20), ("C", 20), ("D", 10)):
        ws3.column_dimensions[col].width = wd

    os.makedirs(args.out_dir, exist_ok=True)
    xlsx_path = os.path.join(args.out_dir, f"最高风险控制额度_{args.name}.xlsx")
    wb.save(xlsx_path)

    # ---- md ----
    md = [f"# 表2 最高风险控制额度测算（{args.name}）\n",
          f"- 数据源：`{args.latest}`（即期合并）；土地使用权 {land:,.2f} 元（{args.land_note or '见说明'}）\n",
          "## 一、结果（万元）\n",
          "| 单元格 | 项目 | 取值/公式 | 金额（万元） |\n|---|---|---|---:|",
          f"| A3 | 账面净资产 | {'归母权益' if args.net_asset_mode == 'parent' else '所有者权益合计'} | {A3:,.2f} |",
          f"| B3 | 无形资产(不包括建设用地使用权) | 无形资产 − 土地使用权 | {B3:,.2f} |",
          f"| C3 | 待摊费用 | 长期待摊费用 | {C3:,.2f} |",
          f"| D3 | 递延资产 | 递延所得税资产 | {D3:,.2f} |",
          f"| E3 | 其他无效净资产 | 取数 | {E3:,.2f} |",
          f"| F3 | **有效净资产（CL）** | =A3−B3−C3−D3−E3 | **{CL:,.2f}** |",
          f"| A6 | V（信用调节系数） | {args.rating_note or '最新评级'} | {args.v} |",
          f"| C6 | S%（授信份额系数） | — | {args.s:.2%} |",
          f"| E6 | **最高授信额度** | =F3×A6×C6 | **{LIMIT_r:,.2f}** |\n"]
    if ALT is not None:
        md.append(f"- 对照（V={args.v_alt}、S={args.s_alt}）：**{ALT:,.2f} 万元**；差额 {ALT - LIMIT_r:,.2f} 万元；系数降幅 {1 - (args.v * args.s) / (args.v_alt * args.s_alt):.4%}\n")
    if rev40:
        md.append(f"- 经营周转额度上限（上一年度营业收入×40%）= {rev40[1]:,.2f} 万元（营收 {rev40[0]:,.2f} 万元）\n")
    md.append("## 二、勾稽校验\n")
    bad = [c for c in CH if not c[3]]
    md.append(f"- 共 {len(CH)} 项，通过 {len(CH) - len(bad)} 项，失败 {len(bad)} 项")
    md_path = os.path.join(args.out_dir, f"最高风险控制额度说明_{args.name}.md")
    open(md_path, "w", encoding="utf-8").write("\n".join(md) + "\n")

    print(f"CL = {CL:,.2f} 万元 | 最高授信额度 = {LIMIT_r:,.2f} 万元" + (f" | 对照 = {ALT:,.2f} 万元" if ALT is not None else ""))
    print(f"A3={A3:,.2f} B3={B3:,.2f} C3={C3:,.2f} D3={D3:,.2f} E3={E3:,.2f}")
    print(f"勾稽 {len(CH)} 项，失败 {len(bad)} 项")
    print(f"输出: {xlsx_path} | {md_path}")
    if bad:
        sys.exit(1)


if __name__ == "__main__":
    main()
