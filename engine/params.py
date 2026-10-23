# -*- coding: utf-8 -*-
"""法人参数读写与持久化。

- xlsx 读写：兼容现有 法人参数.xlsx（10 列，覆盖列黄色高亮）
- JSON 持久化：应用内存储（界面编辑自动保存，下次打开沿用）
"""
import json
import os

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

PARAM_COLUMNS = [
    '法人代码', '法人名称', '主责人', '大区',
    '智屏目标毛利率', '空调目标毛利率', '智屏调整策略', '空调调整策略',
    '智屏调整系数覆盖', '空调调整系数覆盖',
]
OVERRIDE_COLS = {'智屏调整系数覆盖', '空调调整系数覆盖'}


class ParamsError(Exception):
    pass


def validate(df):
    """校验列齐全；返回规范化的 DataFrame（列顺序、类型）"""
    missing = [c for c in PARAM_COLUMNS if c not in df.columns]
    if missing:
        raise ParamsError('法人参数表缺少列: %s' % ', '.join(missing))
    out = df[PARAM_COLUMNS].copy()
    out['法人代码'] = out['法人代码'].astype(str).str.strip()
    out['法人名称'] = out['法人名称'].astype(str).str.strip()
    return out


def load_params(path):
    """从 xlsx 读取法人参数 → DataFrame"""
    if not os.path.exists(path):
        raise ParamsError('文件不存在: %s' % path)
    try:
        df = pd.read_excel(path)
    except Exception as e:
        raise ParamsError('读取法人参数失败: %s' % e)
    return validate(df)


def load_params_json(path):
    """从 JSON 读取 → DataFrame；文件不存在返回 None"""
    if not os.path.exists(path):
        return None
    with open(path, 'r', encoding='utf-8') as f:
        records = json.load(f)
    if not records:
        return None
    return validate(pd.DataFrame(records))


def save_params_json(df, path):
    """保存 DataFrame → JSON（records 格式）"""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    records = df.where(pd.notna(df), None).to_dict('records')
    # 数值列转 float 保证 JSON 类型干净
    for r in records:
        for c in ('智屏目标毛利率', '空调目标毛利率', '智屏调整系数覆盖', '空调调整系数覆盖'):
            if r.get(c) is not None:
                r[c] = float(r[c])
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(records, f, ensure_ascii=False, indent=2)


def save_params_xlsx(df, path):
    """写回 xlsx：表头样式 + 覆盖列黄色高亮（与现有模板一致）"""
    df = validate(df)
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'

    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill('solid', fgColor='4472C4')
    override_fill = PatternFill('solid', fgColor='FFF2CC')
    thin = Border(*[Side(style='thin')] * 4)

    for c, h in enumerate(PARAM_COLUMNS, 1):
        cell = ws.cell(1, c, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin

    for r_idx, (_, row) in enumerate(df.iterrows(), 2):
        for c_idx, col in enumerate(PARAM_COLUMNS, 1):
            v = row[col]
            cell = ws.cell(r_idx, c_idx, None if pd.isna(v) else (float(v) if col in OVERRIDE_COLS or '毛利率' in col else v))
            cell.border = thin
            if col in OVERRIDE_COLS:
                cell.fill = override_fill
            if col in ('智屏目标毛利率', '空调目标毛利率', '智屏调整系数覆盖', '空调调整系数覆盖'):
                cell.number_format = '0.00%' if '毛利率' in col else '0.000000'

    widths = [10, 30, 10, 12, 14, 14, 16, 16, 16, 16]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + c)].width = w
    try:
        wb.save(path)
    except PermissionError:
        raise ParamsError(
            '文件被占用（可能正在 Excel 中打开），请关闭 %s 后重试'
            % os.path.basename(path))
