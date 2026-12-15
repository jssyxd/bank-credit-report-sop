# -*- coding: utf-8 -*-
"""hx (银行授信系统) 财务报表模板解析与填写的基础库。

解析《报表-模板.xlsx》一类的信贷系统报表模板：
  * 识别每张 sheet 的表头行、科目编码列、其右侧的"数值列"（本年/上年或年末/年初）；
  * 区分"输入格"（可写数）与"公式格"（模板自带勾稽公式，禁止覆盖）；
  * 识别表头的"编制单位/报表日/报表类型/期间类型"位置。

判定规则（与 hx 模板族一致）：
  * 科目编码单元格：值匹配 ^(ZCFZ|SY|XJ|CF|ANNEX|BS)[A-Za-z0-9_-]*$，
    因此表头文字"科目编码"不会被误当作数据行；
  * 某编码列的数值列：从该列第一条有编码的数据行向右扫描，
    只要单元格"空但带数字格式"或"是公式"就纳入，遇到第一个文字单元格即停止。
"""
import re

CODE_RE = re.compile(r'^(ZCFZ|SY|XJ|CF|ANNEX|BS)[A-Za-z0-9_\-]*$')
CODE_HEADER = '科目编码'
# 标准 JSON 中的数据键 -> 模板里可能出现的 sheet 名
DATA_KEY_SYNONYMS = {
    '损益表': ['利润表', '损益表', '利润及利润分配表'],
    '资产负债表': ['资产负债表', '资负表'],
    '现金流量表': ['现金流量表', '现金流表'],
}


def is_code(v):
    return isinstance(v, str) and bool(CODE_RE.match(v.strip()))


def is_formula(v):
    return isinstance(v, str) and v.startswith('=')


def has_number_format(cell):
    f = cell.number_format or ''
    return ('#' in f) or ('0' in f)


def find_header_row(ws):
    """含"科目编码"的行（表头行）。"""
    for r in range(1, min(ws.max_row, 30) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip() == CODE_HEADER:
                return r
    return None


def data_key_for(sheet_name):
    """模板 sheet 名 -> 标准 JSON 中的数据键。"""
    for key, alts in DATA_KEY_SYNONYMS.items():
        if sheet_name in alts:
            return key
    return sheet_name


def parse_sheet(ws):
    """返回该 sheet 的结构：
      {'header_row':int|None, 'panels':[{code_col, value_cols:[...]}],
       'rows':{row: {code_col: code}}, 'formula_cells': set(coord)}
    """
    header = find_header_row(ws)
    panels = []
    code_cols = []
    for c in range(1, ws.max_column + 1):
        if header and isinstance(ws.cell(header, c).value, str) and ws.cell(header, c).value.strip() == CODE_HEADER:
            code_cols.append(c)
    if not code_cols:
        code_cols = sorted({c for c in range(1, ws.max_column + 1)
                            if any(is_code(ws.cell(r, c).value) for r in range(1, ws.max_row + 1))})
    for cc in code_cols:
        first = None
        for r in range(1, ws.max_row + 1):
            if is_code(ws.cell(r, cc).value):
                first = r
                break
        value_cols = []
        if first is not None:
            for c in range(cc + 1, ws.max_column + 1):
                cell = ws.cell(first, c)
                v = cell.value
                # 表头行必须给出该列的含义（年末数/本年实际数/金额…），否则不是数值列
                h = ws.cell(header, c).value if header else None
                if not isinstance(h, str) or not h.strip() or h.strip() == CODE_HEADER:
                    break
                if is_formula(v):
                    value_cols.append(c)
                elif v is None and has_number_format(cell):
                    value_cols.append(c)
                else:
                    break
        panels.append({'code_col': cc, 'value_cols': value_cols})
    rows = {}
    formulas = set()
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if is_formula(cell.value):
                formulas.add(cell.coordinate)
        for p in panels:
            v = ws.cell(r, p['code_col']).value
            if is_code(v):
                rows.setdefault(r, {})[p['code_col']] = v.strip()
    return {'header_row': header, 'panels': panels, 'rows': rows, 'formula_cells': formulas}


def header_slots(ws):
    """表头信息格位置：
      name_cell  公司名称格（"编制单位："右侧第一个非日期格式的空/文本格）
      date_cell  报表日格（该行第一个带 yyyy 日期格式的格）
      scope_cell 报表类型格（"报表类型"右侧格）
      period_cell 期间类型格（"年报/半年报/季报/月报"右侧格）
      title_cell 标题格（A1 合并格）
    """
    out = {'name_cell': None, 'date_cell': None, 'scope_cell': None, 'period_cell': None, 'title_cell': None}
    for r in range(1, min(ws.max_row, 12) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            f = ws.cell(r, c).number_format or ''
            if 'yyyy' in f:
                out['date_cell'] = out['date_cell'] or ws.cell(r, c).coordinate
            if isinstance(v, str) and '编制单位' in v:
                for c2 in range(c + 1, ws.max_column + 1):
                    cell = ws.cell(r, c2)
                    if 'yyyy' in (cell.number_format or ''):
                        continue
                    if cell.value in (None, ''):
                        out['name_cell'] = out['name_cell'] or cell.coordinate
                        break
            if isinstance(v, str) and '报表类型' in v:
                out['scope_cell'] = ws.cell(r, c + 1).coordinate
            if isinstance(v, str) and '/' in v and '年报' in v:
                out['period_cell'] = ws.cell(r, c + 1).coordinate
    if ws['A1'].value is not None:
        out['title_cell'] = 'A1'
    return out


def to_num(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(',', '').replace('，', '').replace(' ', '')
    if s in ('', '-', '－', '—', '–', '/', '不适用', '无'):
        return 0.0
    neg = s.startswith('(') and s.endswith(')')
    if neg:
        s = s[1:-1]
    try:
        x = float(s)
    except ValueError:
        return 0.0
    return -x if neg else x
