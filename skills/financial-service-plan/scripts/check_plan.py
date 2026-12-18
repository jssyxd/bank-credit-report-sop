#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""金融服务方案 / 审议表自检脚本。

用法：
    python check_plan.py <方案.md|方案.docx> [--decisions 待决策清单.md] [--peer 另一版.md] [--json]

检查项（ERROR 阻断提交，WARN 需人工确认）：
  1 禁用与越权表述
  2 中文语境半角逗号
  3 财务简表变化率复算
  4 同业合作情况表金额列取值
  5 简表净利润口径标注
  6 章节完整性
  7 占位符是否已在待决策清单登记
  8 两版核心授信金额一致性（--peer）
"""
import argparse
import json
import re
import sys
import zipfile

ERROR, WARN, INFO = "ERROR", "WARN", "INFO"

BANNED = [
    ("我们", "第一人称，改写为客户/行内主体"),
    ("无感知", "内部口语"),
    ("王总", "内部称谓"),
    ("已批准", "申报件不得断言审批结论"),
    ("予以批准", "申报件不得断言审批结论"),
    ("审批通过本方案", "申报件不得断言审批结论"),
    ("无风险", "禁止绝对化风险表述"),
    ("不存在任何风险", "禁止绝对化风险表述"),
    ("不存在重大风险", "禁止绝对化风险表述"),
    ("无需提供征信授权书", "放款条件由审批委明确，不得替其下结论"),
    ("无需征信授权", "放款条件由审批委明确，不得替其下结论"),
]

# 章节骨架：正文版 / 审议表版
REQUIRED = {
    "正文版": [
        "一、申报信息", "二、客户信息", "三、客户情况介绍", "四、客户需求",
        "（一）客户需求分析", "（二）同业合作情况", "五、产品及金融服务方案",
        "（一）服务方案总述", "（二）产品服务", "（三）综合收益预测", "（四）综合收益简述",
        "六、授信批复情况", "七、方案审核意见",
    ],
    "审议表版": [
        "一、申报信息", "二、客户信息", "三、客户情况介绍", "四、客户需求",
        "（一）客户需求分析", "（二）同业合作情况", "五、产品及金融服务方案",
        "（一）综合服务方案总述", "（二）产品服务", "六、各环节审核意见",
    ],
}

# 占位符 -> 待决策清单中可视为“已登记”的关键词
PLACEHOLDERS = {
    "XXXX": ["XXXX", "方案编号"],
    "公开渠道未获取": ["公开渠道未获取", "核实"],
    "待测算": ["待测算", "测算"],
    "待核实": ["待核实", "待核", "核实"],
    "待补": ["待补", "补充"],
}
# 人员字段允许英文逗号分隔（历史审议表约定）
PERSONNEL_ROW = re.compile(r"秘书|审核人|客户经理主管|主办|审批人")


def num(s):
    """解析数字（允许千分位、百分号、括号负号、破折号）。无法解析返回 None。"""
    if s is None:
        return None
    t = str(s).strip().replace(",", "").replace("，", "").replace("%", "")
    t = t.replace("－", "-").replace("−", "-").replace("（", "-").replace("）", "")
    if t in ("", "-", "--", "—", "–", "/", "N/A", "n/a"):
        return None
    try:
        return float(t)
    except ValueError:
        return None


def md_table(header, rows):
    out = ["| " + " | ".join(str(h) for h in header) + " |",
           "| " + " | ".join(["---"] * len(header)) + " |"]
    for r in rows:
        out.append("| " + " | ".join(str(x) for x in r) + " |")
    return "\n".join(out)


def docx_to_md(path):
    try:
        import docx  # python-docx
    except ImportError:
        raise SystemExit("读取 docx 需要 python-docx：pip install python-docx")
    d = docx.Document(path)
    parts = []
    for p in d.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        style = (p.style.name or "") if p.style is not None else ""
        if style.lower().startswith("heading"):
            lvl = "".join(ch for ch in style if ch.isdigit()) or "2"
            parts.append("#" * min(int(lvl), 6) + " " + t)
        else:
            parts.append(t)
    for tb in d.tables:
        header = [c.text.strip() for c in tb.rows[0].cells]
        rows = [[c.text.strip() for c in r.cells] for r in tb.rows[1:]]
        parts.append(md_table(header, rows))
    return "\n\n".join(parts)


def load_text(path):
    if str(path).lower().endswith(".docx"):
        return docx_to_md(path)
    with open(path, encoding="utf-8") as f:
        return f.read()


def parse_tables(text):
    """返回 [(header_cells, [row_cells...])]。"""
    tables, cur = [], []
    for line in text.splitlines():
        s = line.strip()
        if s.startswith("|"):
            cells = [c.strip() for c in s.strip("|").split("|")]
            cur.append(cells)
        else:
            if cur:
                tables.append(cur)
            cur = []
    if cur:
        tables.append(cur)
    out = []
    for tb in tables:
        if len(tb) < 2 or not re.fullmatch(r":?-{2,}:?", (tb[1][0] if tb[1] else "")):
            continue
        out.append((tb[0], tb[2:]))
    return out


class Report:
    def __init__(self):
        self.items = []

    def add(self, level, check, msg, where=""):
        self.items.append({"level": level, "check": check, "msg": msg, "where": where})

    def errors(self):
        return [i for i in self.items if i["level"] == ERROR]

    def warns(self):
        return [i for i in self.items if i["level"] == WARN]


def check_text(text, rep, label):
    # 1 禁用表述
    for word, why in BANNED:
        for m in re.finditer(re.escape(word), text):
            line = text.count("\n", 0, m.start()) + 1
            rep.add(ERROR, "禁用表述", "出现「%s」（%s）" % (word, why), "%s:%d" % (label, line))

    # 2 中文语境半角逗号
    for line_no, line in enumerate(text.splitlines(), 1):
        if not line.strip():
            continue
        if PERSONNEL_ROW.search(line):        # 人员字段按约定用英文逗号
            continue
        for m in re.finditer(r"[一-鿿],[一-鿿]|[一-鿿],|,[一-鿿]", line):
            ctx = line[max(0, m.start() - 12):m.end() + 12]
            if re.search(r"\d,\d", ctx):      # 千分位数字
                continue
            rep.add(WARN, "半角标点", "中文语境半角逗号：…%s…" % ctx, "%s:%d" % (label, line_no))

    # 3 变化率复算 + 5 净利润口径
    for header, rows in parse_tables(text):
        rate_idx = [i for i, h in enumerate(header) if h.strip() == "变化率"]
        if rate_idx:
            period_cols = [i for i, h in enumerate(header) if h.strip() != "变化率"]
            for row in rows:
                if len(row) < len(header):
                    continue
                item = row[0].strip()
                for i in rate_idx:
                    # 变化率列位于其描述期间之后：取其左侧最近两个期间列（后者为本期）
                    before = [c for c in period_cols if c < i]
                    if len(before) < 2:
                        continue
                    prev_c, cur_c = before[-2], before[-1]
                    cur, prev = num(row[cur_c]), num(row[prev_c])
                    stated = num(row[i])
                    if cur is None or prev is None or stated is None:
                        continue
                    if prev == 0:
                        rep.add(INFO, "变化率", "%s：上期为 0，不复算" % item, label)
                        continue
                    exp = (cur - prev) / abs(prev) * 100.0
                    if abs(exp - stated) > 0.02:
                        rep.add(ERROR, "变化率", "%s：表内 %.2f%%，复算 %.2f%%（%s→%s）"
                                % (item, stated, exp, header[prev_c], header[cur_c]), label)
                if item.startswith("净利润") and "合并" not in item:
                    rep.add(ERROR, "口径标注", "简表「%s」未标注合并口径" % item, label)

    # 4 同业合作情况表
    for header, rows in parse_tables(text):
        if not any("同业合作银行" in h for h in header):
            continue
        try:
            i_amt = [i for i, h in enumerate(header) if "授信" in h or "用信" in h]
        except ValueError:
            i_amt = []
        for row in rows:
            for i in i_amt:
                if i >= len(row):
                    continue
                v = row[i].strip()
                if v in ("--", "—", "") or num(v) is not None:
                    continue
                rep.add(ERROR, "同业表", "同业合作情况表金额列出现非 '--'/数值内容：%s" % v, label)

    # 6 章节完整性
    kind = "审议表版" if "审议表" in label else "正文版"
    for sec in REQUIRED[kind]:
        if sec not in text:
            rep.add(ERROR, "章节缺失", "缺少章节「%s」" % sec, label)
    for sec in REQUIRED["正文版"]:
        if sec not in REQUIRED[kind] and sec not in text:
            rep.add(INFO, "章节", "审议表版按体例不含「%s」" % sec, label)
    if kind == "审议表版" and "正文版" not in text:
        rep.add(WARN, "章节", "审议表版缺正文版专属章节，但未见指向正文版的说明", label)

    # 注记行
    if "|" in text and "> 注：" not in text and "注：" not in text:
        rep.add(WARN, "注记", "全文未见表下注记行", label)


def check_placeholders(text, decisions, rep, label):
    if decisions is None:
        return
    with open(decisions, encoding="utf-8") as f:
        dec = f.read()
    for ph, keys in PLACEHOLDERS.items():
        if ph in text and not any(k in dec for k in keys):
            rep.add(ERROR, "占位符", "占位符「%s」未登记在待决策清单" % ph, label)


def check_peer(text, peer_text, rep, label):
    pat = re.compile(r"拟申报授信(?:额度|金额)（万元）\s*\|\s*([\d,.]+)")
    a = pat.search(text)
    b = pat.search(peer_text)
    if a and b and a.group(1) != b.group(1):
        rep.add(ERROR, "两版一致性", "授信金额不一致：%s=%s，对方=%s" % (label, a.group(1), b.group(1)), label)


def main():
    ap = argparse.ArgumentParser(description="金融服务方案/审议表自检")
    ap.add_argument("plan", help="方案 md 或 docx")
    ap.add_argument("--decisions", help="待决策清单 md（用于占位符登记检查）")
    ap.add_argument("--peer", help="另一版方案 md（用于两版一致性检查）")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    args = ap.parse_args()

    label = str(args.plan).split("\\")[-1].split("/")[-1]
    text = load_text(args.plan)
    rep = Report()
    check_text(text, rep, label)
    check_placeholders(text, args.decisions, rep, label)
    if args.peer:
        check_peer(text, load_text(args.peer), rep, label)

    if args.json:
        print(json.dumps({"file": label, "items": rep.items,
                          "errors": len(rep.errors()), "warnings": len(rep.warns())},
                         ensure_ascii=False, indent=2))
    else:
        for it in rep.items:
            print("[%s] %s | %s %s" % (it["level"], it["check"], it["msg"],
                                       ("@" + it["where"]) if it["where"] else ""))
        print("---- %s: ERROR %d / WARN %d / INFO %d" %
              (label, len(rep.errors()), len(rep.warns()),
               len([i for i in rep.items if i["level"] == INFO])))
    return 1 if rep.errors() else 0


if __name__ == "__main__":
    sys.exit(main())
