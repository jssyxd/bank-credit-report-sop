# -*- coding: utf-8 -*-
"""按标准 JSON 把数据填进 hx 财务报表模板（只写输入格，模板公式保持原样）。

用法：
  python fill_hx_template.py --template 报表-模板.xlsx --data mapped.json \
         --config sets.json --outdir out/

标准数据 JSON（每套报表一个 key）：
  {"2025年报_合并": {
      "资产负债表": {"ZCFZ01": ["货币资金", 2377113084.72, 1836721352.98], ...},
      "损益表":     {"SY01": ["一、营业总收入", 2928466939.18, 2651688888.16], ...},
      "现金流量表": {"XJ01": ["销售商品、提供劳务收到的现金", 2126813002.30, ...]}}}
  列表 = [科目名, 本期数, 上期数]（上期数可缺省）。

config JSON：
  {"company": "上海移远通信技术股份有限公司",
   "sets": {"2025年报_合并": {
        "out": "xxx.xlsx", "scope": "合并", "period_type": "年报",
        "end_date": "2025年12月31日",
        "cf_title": "合   并   现    金    流    量    表",
        "profit_dist": {"cur":   {"opening":…, "surplus":…, "closing":…},
                        "prior": {"opening":…, "surplus":…, "closing":…}}}}}
"""
import argparse
import datetime
import json
import os
import shutil
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from hx_template import (CODE_HEADER, data_key_for, header_slots, is_code,  # noqa: E402
                          is_formula, parse_sheet, to_num)

DIST_CODES = ('SY32', 'SY33', 'SY34', 'SY35')   # 期初未分配利润/提取盈余公积/应付股利/转作资本


def entry(sheet_data, code):
    v = sheet_data.get(code)
    if v is None:
        return None, None, None
    if isinstance(v, (list, tuple)):
        name = v[0] if len(v) > 0 else None
        cur = v[1] if len(v) > 1 else None
        pri = v[2] if len(v) > 2 else None
    elif isinstance(v, dict):
        name, cur, pri = v.get('name'), v.get('cur'), v.get('prior')
    else:
        name, cur, pri = None, v, None
    return name, cur, pri


def parse_date(s):
    if not s:
        return None
    s = str(s).strip()
    for fmt in ('%Y年%m月%d日', '%Y-%m-%d', '%Y/%m/%d', '%Y年%m月%d', '%Y.%m.%d'):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def build_dist(s, pd, col, net_code):
    """利润分配 4 行：期初/提取取配置；应付股利倒轧 = 归母净利 + 期初 - 提取 - 期末。"""
    idx = 1 if col == 'cur' else 2
    opening = to_num(pd[col]['opening'])
    surplus = to_num(pd[col]['surplus'])
    closing = to_num(pd[col]['closing'])
    isheet = s.get('损益表', {})
    _, net_a, net_b = entry(isheet, net_code)
    if net_a is None and net_b is None:
        _, net_a, net_b = entry(isheet, 'SY30')
    net = to_num(net_a if idx == 1 else net_b)
    dividend = net + opening - surplus - closing
    return {'SY32': opening, 'SY33': surplus, 'SY34': dividend, 'SY35': 0.0}, dividend


def fill_set(wb, s, cfg, report):
    company = cfg.get('company') or ''
    scope = cfg.get('scope') or ''
    period = cfg.get('period_type') or ''
    date = parse_date(cfg.get('end_date'))
    titles = dict(cfg.get('titles') or {})
    if cfg.get('cf_title'):
        titles.setdefault('现金流量表', cfg['cf_title'])
    net_code = cfg.get('net_parent_code') or ('SY31' if scope == '合并' else 'SY30')

    dist_vals = {}
    if cfg.get('profit_dist'):
        for col in ('cur', 'prior'):
            vals, div = build_dist(s, cfg['profit_dist'], col, net_code)
            dist_vals[col] = vals
            report.setdefault('derived', {})[col] = {'应付普通股股利': div}
        # 期末未分配利润与资产负债表交叉校验
        _, bs_cur, _ = entry(s.get('资产负债表', {}), 'ZCFZ75')
        if bs_cur is not None:
            d = to_num(bs_cur) - to_num(cfg['profit_dist']['cur']['closing'])
            if abs(d) > 0.01:
                report.setdefault('warnings', []).append(
                    '利润分配期末未分配利润 %.2f 与资产负债表 ZCFZ75 %.2f 不符' % (
                        to_num(cfg['profit_dist']['cur']['closing']), to_num(bs_cur)))

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        key = data_key_for(sheet_name)
        sheet_data = s.get(key, {})
        struct = parse_sheet(ws)
        loc = {}
        for r, cols in struct['rows'].items():
            for cc, code in cols.items():
                loc[code] = (r, cc)
        for code in sheet_data:
            if code not in loc:
                report.setdefault('data_not_in_template', []).append('%s:%s' % (key, code))
        # 以模板科目为准逐行填：源数据没有的科目写 0（银行/保险专用科目、少数股东权益等）
        for code, (r, cc) in sorted(loc.items()):
            if dist_vals and code in DIST_CODES:
                continue          # 利润分配 4 行由倒轧逻辑统一写入
            if code not in sheet_data:
                report.setdefault('no_data', []).append('%s:%s' % (key, code))
            name, cur, pri = entry(sheet_data, code)
            panel = next((p for p in struct['panels'] if p['code_col'] == cc), None)
            if not panel or not panel['value_cols']:
                report.setdefault('no_value_cell', []).append('%s:%s' % (key, code))
                continue
            for i, val in enumerate((cur, pri)):
                if i >= len(panel['value_cols']):
                    continue
                cell = ws.cell(r, panel['value_cols'][i])
                if is_formula(cell.value):
                    report.setdefault('skipped_formula', []).append(cell.coordinate)
                    continue
                cell.value = to_num(val)
                report.setdefault('written', []).append(cell.coordinate)
        # 利润分配：SY32..SY35 的数值直接写（数据里没有时用倒轧值）
        if key == '损益表' and dist_vals:
            for col, vcols in (('cur', 0), ('prior', 1)):
                for code, val in dist_vals[col].items():
                    if code not in loc:
                        continue
                    r, cc = loc[code]
                    panel = next((p for p in struct['panels'] if p['code_col'] == cc), None)
                    if not panel or vcols >= len(panel['value_cols']):
                        continue
                    cell = ws.cell(r, panel['value_cols'][vcols])
                    if is_formula(cell.value):
                        report.setdefault('skipped_formula', []).append(cell.coordinate)
                        continue
                    cell.value = val
                    report.setdefault('written', []).append(cell.coordinate)
        # 表头
        slots = header_slots(ws)
        if company and slots['name_cell']:
            ws[slots['name_cell']] = company
        if cfg.get('end_date') and slots['date_cell']:
            # 默认写文本（信贷系统按文本读报表日）；config 设 "date_as":"date" 时写日期值
            ws[slots['date_cell']] = date if (cfg.get('date_as') == 'date' and date) else cfg.get('end_date')
        if scope and slots['scope_cell']:
            ws[slots['scope_cell']] = scope
        if period and slots['period_cell']:
            ws[slots['period_cell']] = period
        t = titles.get(sheet_name)
        if t and slots['title_cell']:
            ws[slots['title_cell']] = t


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--template', required=True)
    ap.add_argument('--data', required=True)
    ap.add_argument('--config', required=True)
    ap.add_argument('--outdir', required=True)
    a = ap.parse_args()
    with open(a.data, encoding='utf-8') as f:
        data = json.load(f)
    with open(a.config, encoding='utf-8') as f:
        cfg = json.load(f)
    os.makedirs(a.outdir, exist_ok=True)
    company = cfg.get('company', '')
    summary = {}
    for key, setcfg in cfg['sets'].items():
        if key not in data:
            print('[fill] 缺少数据套件: %s' % key)
            continue
        sc = dict(setcfg)
        sc.setdefault('company', company)
        out = os.path.join(a.outdir, setcfg['out'])
        shutil.copyfile(a.template, out)
        wb = openpyxl.load_workbook(out)
        report = {'set': key, 'out': out}
        fill_set(wb, data[key], sc, report)
        wb.save(out)
        summary[key] = report
        print('[fill] %-16s -> %s (写入 %d 格)' % (
            key, setcfg['out'], len(report.get('written', []))))
    with open(os.path.join(a.outdir, 'fill_report.json'), 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=1)
    return 0


if __name__ == '__main__':
    sys.exit(main())
