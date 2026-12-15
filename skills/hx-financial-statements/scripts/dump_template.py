# -*- coding: utf-8 -*-
"""dump hx 报表模板的结构（表头、科目编码列、其右侧数值列、表头信息格位置）。

用法：python dump_template.py 报表-模板.xlsx [--out structure.json] [--sheet 资产负债表]
"""
import argparse
import json
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from hx_template import header_slots, parse_sheet  # noqa: E402


def dump(path, only=None):
    wb = openpyxl.load_workbook(path)
    out = {'file': os.path.basename(path), 'sheets': {}}
    for name in wb.sheetnames:
        if only and name != only:
            continue
        ws = wb[name]
        st = parse_sheet(ws)
        rows = []
        for r in sorted(st['rows']):
            items = []
            for cc, code in sorted(st['rows'][r].items()):
                label = None
                for c in range(cc - 1, 0, -1):     # 科目名在编码列左侧最近的一列
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and v.strip():
                        label = v.strip()
                        break
                items.append({'code': code, 'code_col': cc, 'label': label})
            if items:
                rows.append({'row': r, 'items': items})
        out['sheets'][name] = {
            'max_row': ws.max_row, 'max_column': ws.max_column,
            'header_row': st['header_row'],
            'panels': [{'code_col': p['code_col'], 'value_cols': p['value_cols']} for p in st['panels']],
            'header_slots': header_slots(ws),
            'rows': rows,
            'formula_cells': sorted(st['formula_cells']),
        }
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('template')
    ap.add_argument('--out')
    ap.add_argument('--sheet')
    ap.add_argument('--codes', action='store_true', help='只列出科目编码与行号')
    a = ap.parse_args()
    d = dump(a.template, a.sheet)
    if a.out:
        with open(a.out, 'w', encoding='utf-8') as f:
            json.dump(d, f, ensure_ascii=False, indent=1)
        print('[dump] 已写出 %s' % a.out)
    if a.codes:
        for name, sh in d['sheets'].items():
            print('== %s (表头行 %s, 面板 %s)' % (
                name, sh['header_row'], [(p['code_col'], p['value_cols']) for p in sh['panels']]))
            for r in sh['rows']:
                for it in r['items']:
                    print('  row %-4d %-14s %s' % (r['row'], it['code'], it['label']))
    else:
        print(json.dumps(d, ensure_ascii=False, indent=1))
    return 0


if __name__ == '__main__':
    sys.exit(main())
