# -*- coding: utf-8 -*-
"""用 Excel COM 重算填好的模板，并按检查表逐项核对勾稽关系。

用法：
  python recalc_verify.py --data mapped.json --config sets.json --dir out/ [--no-recalc]

config 中的检查表（可选，缺省用 references/default_checks.json）：
  {"checks": [
     {"name":"BS 流动资产合计 C33","sheet":"资产负债表","cell":"C33",
      "src":{"sheet":"资产负债表","code":"ZCFZ18","col":1},"tol":0.01},
     {"name":"BS 归母权益合计 G63","sheet":"资产负债表","cell":"G63",
      "srcs":[{"sheet":"资产负债表","code":"ZCFZ77"},{"sheet":"资产负债表","code":"ZCFZ79"}],"col":1},
     {"name":"BS 平衡 C66=G66","sheet":"资产负债表","cell":"C66",
      "equals":{"sheet":"资产负债表","cell":"G66"}},
     {"name":"IS 营业总成本 D12=分项和","sheet":"利润表","cell":"D12",
      "sum_cells":[{"sheet":"利润表","cell":"D13"}, "..."]},
     {"name":"IS 上年期末未分配利润 I16","sheet":"利润表","cell":"I16",
      "config_path":"profit_dist.prior.closing"}]}
  ]
  col: 1=本期数，2=上期数；srcs 为"任一存在即用"（合并/本部通用）。
"""
import argparse
import json
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from hx_template import to_num  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_CHECKS = os.path.join(HERE, '..', 'references', 'default_checks.json')


def recalc(paths):
    import win32com.client as win32
    xl = win32.Dispatch('Excel.Application')
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        for p in paths:
            wb = xl.Workbooks.Open(os.path.abspath(p))
            xl.CalculateFullRebuild()
            wb.Save()
            wb.Close(SaveChanges=False)
            print('[recalc] %s' % os.path.basename(p))
    finally:
        xl.Quit()


def entry(sheet_data, code):
    v = sheet_data.get(code)
    if v is None:
        return None
    if isinstance(v, (list, tuple)):
        return v[1] if len(v) > 1 else None
    if isinstance(v, dict):
        return v.get('cur')
    return v


def pick(data, spec, col):
    """按 codes 列表取第一个存在的源值。"""
    for s in spec.get('srcs', []):
        sheet = data.get(data_key(s.get('sheet')), {})
        code = s['code']
        if code in sheet:
            vals = sheet[code]
            if isinstance(vals, dict):
                v = vals.get('cur') if col == 1 else vals.get('prior')
            elif isinstance(vals, (list, tuple)):
                v = vals[col] if len(vals) > col else None
            else:
                v = vals
            return v, code
    return None, None


def data_key(sheet):
    return {'利润表': '损益表'}.get(sheet, sheet)


def run_checks(wb, data, setcfg, checks):
    rows = []

    def cellv(sheet, cell):
        return wb[sheet][cell].value

    def add(name, got, exp, tol=0.01):
        if exp is None:
            rows.append((name, got, None, 'SKIP(无源)'))
        elif got is None:
            rows.append((name, got, exp, 'MISSING'))
        else:
            d = to_num(got) - to_num(exp)
            rows.append((name, got, exp, 'OK' if abs(d) <= tol else 'DIFF %.2f' % d))

    for chk in checks:
        sheet = chk['sheet']
        cell = chk['cell']
        got = cellv(sheet, cell)
        tol = chk.get('tol', 0.01)
        if 'equals' in chk:
            e = chk['equals']
            add(chk['name'], got, cellv(e['sheet'], e['cell']), tol)
        elif 'sum_cells' in chk:
            items = chk['sum_cells']
            if items and isinstance(items[0], dict):
                tot = sum(to_num(cellv(i['sheet'], i['cell'])) for i in items)
            else:
                tot = sum(to_num(cellv(sheet, c)) for c in items)
            add(chk['name'], got, tot, tol)
        elif 'value' in chk:
            add(chk['name'], got, chk['value'], tol)
        elif 'config_path' in chk:
            node = setcfg
            for part in chk['config_path'].split('.'):
                node = (node or {}).get(part) if isinstance(node, dict) else None
            add(chk['name'], got, node, tol)
        else:
            spec = chk.get('src') or {'srcs': chk.get('srcs', [])}
            exp, _ = pick(data, spec, chk.get('col', 1))
            add(chk['name'], got, exp, tol)
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--data', required=True)
    ap.add_argument('--config', required=True)
    ap.add_argument('--dir', required=True)
    ap.add_argument('--no-recalc', action='store_true')
    ap.add_argument('--checks')
    a = ap.parse_args()
    with open(a.data, encoding='utf-8') as f:
        data = json.load(f)
    with open(a.config, encoding='utf-8') as f:
        cfg = json.load(f)
    if a.checks:
        with open(a.checks, encoding='utf-8') as f:
            checks = json.load(f)['checks']
    else:
        with open(DEFAULT_CHECKS, encoding='utf-8') as f:
            checks = json.load(f)['checks']
    paths = [os.path.join(a.dir, sc['out']) for sc in cfg['sets'].values()]
    if not a.no_recalc:
        recalc(paths)
    report = {}
    bad = 0
    for key, sc in cfg['sets'].items():
        path = os.path.join(a.dir, sc['out'])
        wb = openpyxl.load_workbook(path, data_only=True)
        set_checks = checks + (sc.get('extra_checks') or [])
        rows = run_checks(wb, data[key], sc, set_checks)
        wb.close()
        for r in rows:
            if r[3].startswith('DIFF') or r[3] == 'MISSING':
                bad += 1
        report[key] = [{'name': r[0], 'got': r[1], 'exp': r[2], 'status': r[3]} for r in rows]
        n_ok = sum(1 for r in rows if r[3] == 'OK')
        print('[verify] %-16s %d/%d 通过' % (key, n_ok, len(rows)))
        for r in rows:
            if not (r[3] == 'OK' or r[3].startswith('SKIP')):
                print('    ! %s: got=%s exp=%s (%s)' % r)
    with open(os.path.join(a.dir, 'verify_report.json'), 'w', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print('[verify] 合计 %d 项问题' % bad)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
