# -*- coding: utf-8 -*-
"""导出 v2 结构 Excel（与 run.py v2 输出一致）：

SAP明细 | 智屏净供价 | 空调净供价 | 法人参数 | 法人逐型号明细 | 汇总表 | 计算逻辑说明
- 明细表：数值（由 calc 算好）
- 汇总表：公式（SUMIFS 联动明细表 + SAP明细，改参数可刷新）
- 法人参数 sheet 写入当前参数（而非源文件副本，保证与界面编辑同步）
"""
import os

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

from . import calc

# ── 常量 ──────────────────────────────────────────────
TV_PRODUCT_LINE = calc.TV_PRODUCT_LINE
AC_PRODUCT_LINE = calc.AC_PRODUCT_LINE
NON_TV_CHANNEL = calc.NON_TV_CHANNEL
VAT_DIVISOR = calc.VAT_DIVISOR

HEADER_FILL = PatternFill('solid', fgColor='4472C4')
HEADER_FONT_WHITE = Font(bold=True, size=11, color='FFFFFF')
THIN_BORDER = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
NUM_FMT_AMOUNT = '#,##0.00'
NUM_FMT_PCT = '0.00%'
NUM_FMT_COEF = '0.000000'

# 明细表列号（1 基）
D_CODE, D_NAME, D_MATCODE, D_MATNAME, D_LINE = 1, 2, 3, 4, 5
D_QTY, D_REV = 6, 7
D_TARGET_PCT, D_TARGET_PROFIT, D_TARGET_COST = 8, 9, 10
D_NET_COST, D_COEF, D_BOOK_PROFIT, D_BOOK_PCT = 11, 12, 13, 14

# 汇总表列号（1 基）
S_OWNER, S_CODE, S_NAME = 1, 2, 3
S_TV_BOOK, S_TV_TARGET, S_TV_COEF, S_TV_STRAT = 4, 5, 6, 7
S_AC_BOOK, S_AC_TARGET, S_AC_COEF, S_AC_STRAT = 8, 9, 10, 11
S_NONTV_PROFIT, S_NONTV_REV, S_NONTV_PCT, S_NOTE = 12, 13, 14, 15


class WriterError(Exception):
    pass


def copy_sheet_from_file(wb_out, filepath, target_name):
    """将外部 Excel 文件的第一个 sheet 快速复制到输出 workbook（pandas 批量写入）"""
    if not os.path.exists(filepath):
        raise WriterError('源文件不存在: %s' % filepath)
    try:
        df = pd.read_excel(filepath, header=None)
    except Exception as e:
        raise WriterError('读取 %s 失败: %s' % (filepath, e))
    ws_out = wb_out.create_sheet(title=target_name)
    for r_idx, row in df.iterrows():
        for c_idx, val in enumerate(row):
            if pd.notna(val):
                ws_out.cell(r_idx + 1, c_idx + 1, val)


def write_params_sheet(wb, params_df):
    """法人参数 sheet：写入当前参数（表头 + 覆盖列黄色高亮）"""
    from .params import PARAM_COLUMNS, OVERRIDE_COLS

    ws = wb.create_sheet('法人参数')
    override_fill = PatternFill('solid', fgColor='FFF2CC')
    for c, h in enumerate(PARAM_COLUMNS, 1):
        cell = ws.cell(1, c, h)
        cell.font = HEADER_FONT_WHITE
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center')
        cell.border = THIN_BORDER
    for r_idx, (_, row) in enumerate(params_df.iterrows(), 2):
        for c_idx, col in enumerate(PARAM_COLUMNS, 1):
            v = row[col]
            if pd.isna(v):
                continue
            val = float(v) if col in OVERRIDE_COLS or '毛利率' in col else v
            cell = ws.cell(r_idx, c_idx, val)
            cell.border = THIN_BORDER
            if col in OVERRIDE_COLS:
                cell.fill = override_fill
            if col in ('智屏目标毛利率', '空调目标毛利率', '智屏调整系数覆盖', '空调调整系数覆盖'):
                cell.number_format = '0.00%' if '毛利率' in col else '0.000000'
    for c, w in enumerate([10, 30, 10, 12, 14, 14, 16, 16, 16, 16], 1):
        ws.column_dimensions[get_column_letter(c)].width = w


def write_detail_sheet(wb, detail_df):
    """法人逐型号明细：平面数值表 + 自动筛选"""
    ws = wb.create_sheet('法人逐型号明细')
    for c, h in enumerate(calc.DETAIL_COLUMNS, 1):
        cell = ws.cell(1, c, h)
        cell.font = HEADER_FONT_WHITE
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center')
        cell.border = THIN_BORDER

    for w, c in zip([10, 28, 18, 20, 18, 10, 14, 11, 13, 13, 13, 12, 13, 11], range(1, 15)):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = 'A2'

    for r_idx, (_, row) in enumerate(detail_df.iterrows(), 2):
        for c_idx, col in enumerate(calc.DETAIL_COLUMNS, 1):
            v = row[col]
            if pd.isna(v):
                continue
            cell = ws.cell(r_idx, c_idx, v)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal='center')
            if col in ('数量', '销售收入', '目标毛利额', '目标成本', '净供价成本', '账面毛利'):
                cell.number_format = NUM_FMT_AMOUNT
            elif col in ('目标毛利率', '账面毛利率'):
                cell.number_format = NUM_FMT_PCT
            elif col == '调整系数':
                cell.number_format = NUM_FMT_COEF

    last = len(detail_df) + 1
    if last > 1:
        ws.auto_filter.ref = 'A1:N%d' % last


def _sumifs_expr(col_letter, code_cell, line):
    return (
        f'SUMIFS(法人逐型号明细!{col_letter}:{col_letter},'
        f'法人逐型号明细!A:A,{code_cell},'
        f'法人逐型号明细!E:E,"{line}")'
    )


def write_summary_sheet(wb, result, params_df):
    """汇总表：两行表头（分组合并）+ SUMIFS 公式"""
    ws = wb.create_sheet('汇总表')
    top_headers = ['主责人', '法人代码', '法人名称', '智屏', '', '', '',
                   '空调', '', '', '', '非智屏空调', '', '', '备注']
    bottom_headers = ['', '', '', '账面毛利率', '目标毛利率', '调整系数', '调整策略',
                      '账面毛利率', '目标毛利率', '调整系数', '调整策略',
                      '毛利', '收入', '毛利率', '备注']
    for c, h in enumerate(top_headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = HEADER_FONT_WHITE
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center')
        cell.border = THIN_BORDER
    for c, h in enumerate(bottom_headers, 1):
        cell = ws.cell(2, c, h)
        cell.font = Font(bold=True, size=10)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center')
        cell.border = THIN_BORDER
    ws.merge_cells('D1:G1')
    ws.merge_cells('H1:K1')
    ws.merge_cells('L1:N1')
    for c, w in enumerate([8, 10, 28, 12, 12, 12, 16, 12, 12, 12, 16, 14, 14, 10, 14], 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = 'C3'

    has_data = result['has_data']
    non_tv_names = result['non_tv_names']

    def fmt(v):
        if v is None or (isinstance(v, float) and v != v):  # NaN
            return None
        return v

    r = 3
    for _, param in params_df.iterrows():
        corp_code = str(param['法人代码']).strip()
        corp_name = str(param['法人名称'])
        owner = str(param['主责人']) if pd.notna(param['主责人']) else ''
        tv_target = float(param['智屏目标毛利率']) if pd.notna(param['智屏目标毛利率']) else None
        ac_target = float(param['空调目标毛利率']) if pd.notna(param['空调目标毛利率']) else None
        tv_strat = str(param['智屏调整策略']) if pd.notna(param['智屏调整策略']) else '不调整'
        ac_strat = str(param['空调调整策略']) if pd.notna(param['空调调整策略']) else '不调整'
        tv_override = float(param['智屏调整系数覆盖']) if pd.notna(param['智屏调整系数覆盖']) else None
        ac_override = float(param['空调调整系数覆盖']) if pd.notna(param['空调调整系数覆盖']) else None

        ws.cell(r, S_OWNER, owner)
        ws.cell(r, S_CODE, corp_code)
        ws.cell(r, S_NAME, corp_name)

        data = has_data.get(corp_code, {'tv': False, 'ac': False})

        # ── 智屏 ──
        if data['tv'] and tv_target is not None:
            rev_expr = _sumifs_expr('G', f'B{r}', TV_PRODUCT_LINE)
            cost_expr = _sumifs_expr('K', f'B{r}', TV_PRODUCT_LINE)
            ws.cell(r, S_TV_BOOK).value = f'=({rev_expr}-{cost_expr})/{rev_expr}'
            ws.cell(r, S_TV_BOOK).number_format = NUM_FMT_PCT
            ws.cell(r, S_TV_TARGET, tv_target).number_format = NUM_FMT_PCT
            if tv_override is not None:
                ws.cell(r, S_TV_COEF, tv_override).number_format = NUM_FMT_COEF
            else:
                ws.cell(r, S_TV_COEF).value = f'=({rev_expr}*(1-E{r})-{cost_expr})/{cost_expr}'
                ws.cell(r, S_TV_COEF).number_format = NUM_FMT_COEF
        elif tv_target is not None:
            ws.cell(r, S_TV_TARGET, tv_target).number_format = NUM_FMT_PCT
        ws.cell(r, S_TV_STRAT, tv_strat)

        # ── 空调 ──
        if data['ac'] and ac_target is not None:
            rev_expr = _sumifs_expr('G', f'B{r}', AC_PRODUCT_LINE)
            cost_expr = _sumifs_expr('K', f'B{r}', AC_PRODUCT_LINE)
            ws.cell(r, S_AC_BOOK).value = f'=({rev_expr}-{cost_expr})/{rev_expr}'
            ws.cell(r, S_AC_BOOK).number_format = NUM_FMT_PCT
            ws.cell(r, S_AC_TARGET, ac_target).number_format = NUM_FMT_PCT
            if ac_override is not None:
                ws.cell(r, S_AC_COEF, ac_override).number_format = NUM_FMT_COEF
            else:
                ws.cell(r, S_AC_COEF).value = f'=({rev_expr}*(1-I{r})-{cost_expr})/{cost_expr}'
                ws.cell(r, S_AC_COEF).number_format = NUM_FMT_COEF
        elif ac_target is not None:
            ws.cell(r, S_AC_TARGET, ac_target).number_format = NUM_FMT_PCT
        ws.cell(r, S_AC_STRAT, ac_strat)

        # ── 非智屏空调（该法人在 SAP 中有此类数据才写公式）──
        if corp_name in non_tv_names:
            ws.cell(r, S_NONTV_PROFIT).value = (
                f'=SUMIFS(SAP明细!AG:AG,SAP明细!AL:AL,C{r},'
                f'SAP明细!I:I,"{NON_TV_CHANNEL}")'
            )
            ws.cell(r, S_NONTV_PROFIT).number_format = NUM_FMT_AMOUNT
            ws.cell(r, S_NONTV_REV).value = (
                f'=SUMIFS(SAP明细!AN:AN,SAP明细!AL:AL,C{r},'
                f'SAP明细!I:I,"{NON_TV_CHANNEL}")'
            )
            ws.cell(r, S_NONTV_REV).number_format = NUM_FMT_AMOUNT
            ws.cell(r, S_NONTV_PCT).value = f'=L{r}/M{r}'
            ws.cell(r, S_NONTV_PCT).number_format = NUM_FMT_PCT
        ws.cell(r, S_NOTE, NON_TV_CHANNEL)

        for c in range(1, 16):
            ws.cell(r, c).border = THIN_BORDER
            ws.cell(r, c).alignment = Alignment(horizontal='center')
        r += 1


def write_logic_doc(wb):
    """计算逻辑说明 sheet"""
    ws = wb.create_sheet('计算逻辑说明')
    for c, w in enumerate([14, 20, 60, 18, 40], 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    headers = ['sheet', '列', '计算方式', '数据来源', '说明']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = HEADER_FONT_WHITE
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center')
        cell.border = THIN_BORDER

    rows = [
        ('法人逐型号明细', '数量', 'SAP明细中 物料编码+产品线+公司代码 三条件汇总', 'SAP明细 U列', 'SUMIFS 聚合'),
        ('法人逐型号明细', '销售收入', '同上，汇总销售收入', 'SAP明细 V列', 'SUMIFS 聚合'),
        ('法人逐型号明细', '目标毛利率', '法人参数表中的目标值', '法人参数表', '法人级参数，一行内所有型号相同'),
        ('法人逐型号明细', '目标毛利额', '销售收入 × 目标毛利率', '本表 销售收入、目标毛利率', ''),
        ('法人逐型号明细', '目标成本', '销售收入 − 目标毛利额', '本表 销售收入、目标毛利额', '实现目标毛利率所需的总成本'),
        ('法人逐型号明细', '净供价成本', '净供价 ÷ 1.13 × 数量', '智屏净供价 F列 / 空调净供价 C列', '1.13=增值税率；编码精确查找，找不到则留空'),
        ('法人逐型号明细', '调整系数', '(目标成本 − 净供价成本) ÷ 净供价成本', '本表 目标成本、净供价成本', '核心指标：内部结算价应上浮(+)/下浮(−)的百分比'),
        ('法人逐型号明细', '账面毛利', '销售收入 − 净供价成本', '本表 销售收入、净供价成本', '调整前的实际毛利'),
        ('法人逐型号明细', '账面毛利率', '账面毛利 ÷ 销售收入', '本表 账面毛利、销售收入', '当前实际毛利率'),
        ('汇总表', '账面毛利率(智屏/空调)', 'SUMIFS(明细!收入) − SUMIFS(明细!净供价成本) 之差 ÷ 收入', '法人逐型号明细 G/K 列', '按 法人代码+产品线 条件汇总'),
        ('汇总表', '目标毛利率', '法人参数表中的目标值', '法人参数表', ''),
        ('汇总表', '调整系数', '有覆盖值 → 直接取覆盖值；否则 (收入×(1−目标毛利率) − 净供价) ÷ 净供价', '法人参数覆盖列', '86A1 沈阳固定 30%'),
        ('汇总表', '非智屏空调毛利/收入', 'SAP明细中 名称=法人名称 且 内部渠道=非智屏空调 的合计', 'SAP明细 AG/AN 列', '非电视品类不逐型号测算，直接取汇总'),
        ('汇总表', '毛利率', '非智屏空调毛利 ÷ 收入', '本表 L/M 列', ''),
    ]
    for r_idx, row in enumerate(rows, 2):
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(
                horizontal='center' if c_idx in (1, 2, 4) else 'left', wrap_text=True)

    note_row = len(rows) + 3
    notes = [
        '说明：',
        '1. 明细表写入计算后的数值（无需刷新）；汇总表是公式，修改参数或数据后按 Ctrl+Alt+F9 刷新即可联动。',
        '2. 目标毛利率为空的法人（不调整）：明细表不输出该产品线，汇总表账面毛利率/调整系数留空。',
        '3. 调整系数为正 → 净供价偏低，内部结算价需上浮；为负 → 需下浮；为 0 → 刚好满足目标。',
        '4. 86A1 沈阳：汇总表调整系数固定 30%（参数表覆盖列填 0.3），为业务约定。',
        '5. 公式引用关系：明细表 ← SAP明细/净供价表/法人参数；汇总表 ← 明细表 + SAP明细。',
    ]
    for i, note in enumerate(notes):
        cell = ws.cell(note_row + i, 1, note)
        ws.merge_cells(start_row=note_row + i, start_column=1,
                       end_row=note_row + i, end_column=5)
        cell.alignment = Alignment(horizontal='left')


def export_excel(output_path, sap_path, tv_cost_path, ac_cost_path, params_df, result):
    """导出 v2 结构 Excel（7 sheets）"""
    wb = Workbook()
    wb.remove(wb.active)
    copy_sheet_from_file(wb, sap_path, 'SAP明细')
    copy_sheet_from_file(wb, tv_cost_path, '智屏净供价')
    copy_sheet_from_file(wb, ac_cost_path, '空调净供价')
    write_params_sheet(wb, params_df)
    write_detail_sheet(wb, result['detail_df'])
    write_summary_sheet(wb, result, params_df)
    write_logic_doc(wb)
    try:
        wb.save(output_path)
    except PermissionError:
        raise WriterError(
            '输出文件被占用（可能正在 Excel 中打开），请关闭 %s 后重试'
            % os.path.basename(output_path))
