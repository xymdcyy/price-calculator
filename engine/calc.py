# -*- coding: utf-8 -*-
"""计算引擎 — 区域法人价格测算的纯数值计算。

与 run.py v2 逻辑完全一致（已验证 16/16 指标与原手工表吻合）。
不依赖任何 GUI，controller / CLI / 测试均可直接调用。

核心入口: compute(sap_df, tv_cost_df, ac_cost_df, params_df) -> dict
"""
import pandas as pd

# ── 常量 ──────────────────────────────────────────────
TV_PRODUCT_LINE = 'TCL_智屏产品线'
AC_PRODUCT_LINE = 'TCL_空调产品线'
NON_TV_CHANNEL = '非智屏空调'
VAT_DIVISOR = 1.13

# SAP 明细列号（0 基）
SAP_COL_COMPANY = 2       # C: 公司代码
SAP_COL_CHANNEL = 8       # I: 内部渠道
SAP_COL_MATCODE = 11      # L: 物料编码
SAP_COL_MATNAME = 12      # M: 物料名称
SAP_COL_PRODUCT_LINE = 18 # S: 产品线
SAP_COL_QTY = 20          # U: 销售数量
SAP_COL_REVENUE = 21      # V: 销售收入
SAP_COL_PROFIT = 32       # AG: 毛利
SAP_COL_NAME = 37         # AL: 名称
SAP_COL_REVENUE2 = 39     # AN: 销售收入

# 成本表价格列（0 基）
TV_COST_PRICE_COL = 5     # F: 客户净供价
AC_COST_PRICE_COL = 2     # C: 整机价格

DETAIL_COLUMNS = [
    '法人代码', '法人名称', '物料编码', '物料名称', '产品线',
    '数量', '销售收入', '目标毛利率', '目标毛利额', '目标成本',
    '净供价成本', '调整系数', '账面毛利', '账面毛利率',
]
SUMMARY_COLUMNS = [
    '主责人', '法人代码', '法人名称',
    '智屏账面毛利率', '智屏目标毛利率', '智屏调整系数', '智屏调整策略',
    '空调账面毛利率', '空调目标毛利率', '空调调整系数', '空调调整策略',
    '非智屏空调毛利', '非智屏空调收入', '非智屏空调毛利率', '备注',
]


def norm_code(v):
    """物料编码规范化：数字转整数串，字符串去尾部 .0（避免 11010101884 vs 11010101884.0 失配）。
    None/NaN → None（让 groupby 的 dropna 语义继续丢弃空编码行，与 v2/手工表一致）"""
    if v is None:
        return None
    if isinstance(v, float):
        if v != v:  # NaN
            return None
        if v.is_integer():
            return str(int(v))
        return str(v)
    if isinstance(v, int):
        return str(v)
    s = str(v).strip()
    if s.endswith('.0'):
        s = s[:-2]
    return s


def load_cost_maps(tv_cost_df, ac_cost_df):
    """构建 物料编码 → 净供价(含税) 查找表；返回 (tv_map, ac_map)"""
    tv_map = {}
    for _, row in tv_cost_df.iloc[1:].iterrows():  # 跳过表头
        code = norm_code(row.iloc[0])
        price = row.iloc[TV_COST_PRICE_COL]
        if code and pd.notna(price):
            try:
                tv_map[code] = float(price)
            except (ValueError, TypeError):
                pass

    ac_map = {}
    for _, row in ac_cost_df.iloc[1:].iterrows():
        code = norm_code(row.iloc[0])
        price = row.iloc[AC_COST_PRICE_COL]
        if code and pd.notna(price):
            try:
                ac_map[code] = float(price)
            except (ValueError, TypeError):
                pass
    return tv_map, ac_map


def _read_params(params_df):
    """法人参数表 → dict[法人代码] = 参数，缺失列容错"""
    required = ['法人代码', '法人名称']
    missing = [c for c in required if c not in params_df.columns]
    if missing:
        raise ValueError('法人参数表缺少列: %s' % ', '.join(missing))

    def get(row, col):
        v = row[col] if col in row.index else None
        if pd.isna(v):
            return None
        return v

    out = {}
    for _, row in params_df.iterrows():
        code = norm_code(row['法人代码'])  # 归一化：'7603.0' / 7603 / '76B3' 统一
        out[code] = {
            'name': str(row['法人名称']),
            'owner': str(get(row, '主责人')) if get(row, '主责人') is not None else '',
            'region': str(get(row, '大区')) if get(row, '大区') is not None else '',
            'tv_target': float(get(row, '智屏目标毛利率')) if get(row, '智屏目标毛利率') is not None else None,
            'ac_target': float(get(row, '空调目标毛利率')) if get(row, '空调目标毛利率') is not None else None,
            'tv_strat': str(get(row, '智屏调整策略')) if get(row, '智屏调整策略') is not None else '不调整',
            'ac_strat': str(get(row, '空调调整策略')) if get(row, '空调调整策略') is not None else '不调整',
            'tv_override': float(get(row, '智屏调整系数覆盖')) if get(row, '智屏调整系数覆盖') is not None else None,
            'ac_override': float(get(row, '空调调整系数覆盖')) if get(row, '空调调整系数覆盖') is not None else None,
        }
    return out


def _numeric_ratio(series, limit=500):
    """非空样本中可转 float 的比例；样本为空返回 0.0。"""
    vals = series.dropna().head(limit)
    if len(vals) == 0:
        return 0.0
    ok = 0
    for v in vals:
        try:
            float(v)
            ok += 1
        except (TypeError, ValueError):
            pass
    return ok / len(vals)


def _code_like_ratio(series, min_len=8, limit=500):
    """非空样本中"形似物料编码"（去空白后长度 ≥ min_len，如 S1X040400009）的比例。
    法人代码（76B3 等仅 4 位）不满足，可区分拿错参数表的情况。"""
    vals = series.dropna().head(limit)
    if len(vals) == 0:
        return 0.0
    return sum(1 for v in vals if len(str(v).strip()) >= min_len) / len(vals)


def sanity_check(sap_df, tv_cost_df, ac_cost_df):
    """输入哨兵：三表都是 header=None 按列位置硬取数，选错文件/列序变更会**静默算错**。
    轻量抽查（列数下限 + 数值列比例），疑似选错文件时立即报错，而不是算出错误结果。
    比例阈值取 0.6（宽松），首行表头文本不影响判定。"""
    problems = []
    if sap_df.shape[1] < SAP_COL_REVENUE2 + 1:
        problems.append('SAP明细列数不足(%d)' % sap_df.shape[1])
    elif (_numeric_ratio(sap_df.iloc[:, SAP_COL_QTY]) < 0.6
          or _numeric_ratio(sap_df.iloc[:, SAP_COL_REVENUE]) < 0.6):
        problems.append('SAP明细的数量/收入列大量非数值')
    if tv_cost_df.shape[1] < TV_COST_PRICE_COL + 1:
        problems.append('智屏净供价列数不足(%d)' % tv_cost_df.shape[1])
    elif (_code_like_ratio(tv_cost_df.iloc[:, 0]) < 0.6
          or _numeric_ratio(tv_cost_df.iloc[:, TV_COST_PRICE_COL]) < 0.6):
        problems.append('智屏净供价编码/价格列结构不符')
    if ac_cost_df.shape[1] < AC_COST_PRICE_COL + 1:
        problems.append('空调净供价列数不足(%d)' % ac_cost_df.shape[1])
    elif (_code_like_ratio(ac_cost_df.iloc[:, 0]) < 0.6
          or _numeric_ratio(ac_cost_df.iloc[:, AC_COST_PRICE_COL]) < 0.6):
        problems.append('空调净供价编码/价格列结构不符')
    if problems:
        raise ValueError('输入文件结构异常，疑似选错文件: %s' % '；'.join(problems))


def compute(sap_df, tv_cost_df, ac_cost_df, params_df):
    """核心计算：逐型号明细 + 汇总数值。

    返回 dict:
      detail_df : DataFrame，14 列平面明细（数值，可筛选）
      summary_df: DataFrame，15 列汇总（每法人一行，无数据列 None）
      has_data  : {法人代码: {'tv': bool, 'ac': bool}}
      stats     : {'detail_rows': n, 'detail_corps': n, 'non_tv_corps': n, 'total_corps': n}
    """
    param_map = _read_params(params_df)

    # ── 成本查找表 ──
    tv_cost_map, ac_cost_map = load_cost_maps(tv_cost_df, ac_cost_df)

    # ── SAP 过滤：只留智屏/空调产品线；公司代码/物料编码归一化（数字/文本/尾.0 统一）──
    sap_filtered = sap_df[
        sap_df.iloc[:, SAP_COL_PRODUCT_LINE].isin([TV_PRODUCT_LINE, AC_PRODUCT_LINE])
    ].copy()
    sap_filtered['_corp_key'] = sap_filtered.iloc[:, SAP_COL_COMPANY].map(norm_code)

    # ── 逐型号明细 ──
    detail_rows = []
    has_data = {}
    for corp_code, params in param_map.items():
        corp_sap = sap_filtered[sap_filtered['_corp_key'] == corp_code]
        has_data[corp_code] = {'tv': False, 'ac': False}

        for line, target, cost_map in [
            (TV_PRODUCT_LINE, params['tv_target'], tv_cost_map),
            (AC_PRODUCT_LINE, params['ac_target'], ac_cost_map),
        ]:
            # 目标毛利率为空 → 不输出该产品线（与原始手工表行为一致）
            if target is None:
                continue

            line_data = corp_sap[corp_sap.iloc[:, SAP_COL_PRODUCT_LINE] == line].copy()
            if line_data.empty:
                continue

            # 物料编码归一化后分组：避免 float 11010101884.0 与 '11010101884' 拆成两行
            line_data['_mat_key'] = line_data.iloc[:, SAP_COL_MATCODE].map(norm_code)
            grouped = line_data.groupby('_mat_key').agg(
                qty=(line_data.columns[SAP_COL_QTY], 'sum'),
                rev=(line_data.columns[SAP_COL_REVENUE], 'sum'),
            ).reset_index()

            is_tv = line == TV_PRODUCT_LINE
            for _, prod in grouped.iterrows():
                mat_code = prod['_mat_key']
                qty = float(prod['qty'])
                rev = float(prod['rev'])
                if qty == 0 and rev == 0:
                    continue  # 全零行跳过；数量0但收入≠0（退货/调整）保留——与原表 SUM 行为一致

                # 物料名称取该物料首行的名称
                mat_name = ''
                name_rows = line_data[line_data['_mat_key'] == mat_code]
                if len(name_rows) > 0 and pd.notna(name_rows.iloc[0, SAP_COL_MATNAME]):
                    mat_name = str(name_rows.iloc[0, SAP_COL_MATNAME])

                # 净供价成本 = 净供价(含税) ÷ 1.13 × 数量
                unit_price = cost_map.get(mat_code)
                net_cost = unit_price / VAT_DIVISOR * qty if unit_price is not None else None

                target_profit = rev * target
                target_cost = rev - target_profit
                # book 无除零风险照算（净供价=0 时 book=rev，与原表行级公式 (F−J) 一致）；
                # 仅调整系数除零时为 None（原表显示 #DIV/0!）
                if net_cost is not None:
                    book_profit = rev - net_cost
                    book_pct = book_profit / rev if rev != 0 else None
                else:
                    book_profit = book_pct = None
                if net_cost not in (None, 0) and net_cost:
                    coef = (target_cost - net_cost) / net_cost
                else:
                    coef = None

                detail_rows.append({
                    '法人代码': corp_code, '法人名称': params['name'],
                    '物料编码': mat_code, '物料名称': mat_name, '产品线': line,
                    '数量': qty, '销售收入': rev, '目标毛利率': target,
                    '目标毛利额': target_profit, '目标成本': target_cost,
                    '净供价成本': net_cost, '调整系数': coef,
                    '账面毛利': book_profit, '账面毛利率': book_pct,
                })
                has_data[corp_code]['tv' if is_tv else 'ac'] = True

    detail_df = pd.DataFrame(detail_rows, columns=DETAIL_COLUMNS)

    # ── 非智屏空调聚合（从 SAP 按 名称+渠道 汇总）──
    non_tv_mask = sap_df.iloc[:, SAP_COL_CHANNEL] == NON_TV_CHANNEL
    non_tv_data = sap_df.loc[non_tv_mask]
    non_tv_agg = {}
    if len(non_tv_data) > 0:
        names = non_tv_data.iloc[:, SAP_COL_NAME].dropna()
        for name in names.unique():
            sub = non_tv_data[non_tv_data.iloc[:, SAP_COL_NAME] == name]
            profit_s = sub.iloc[:, SAP_COL_PROFIT]
            rev_s = sub.iloc[:, SAP_COL_REVENUE2]
            # 列全 NaN → None（真实缺失），不报告为假 0
            non_tv_agg[str(name)] = {
                'profit': float(profit_s.sum()) if profit_s.notna().any() else None,
                'rev': float(rev_s.sum()) if rev_s.notna().any() else None,
            }

    # ── 汇总数值（每法人一行）──
    # 明细聚合：按 法人代码+产品线 汇总 收入/目标成本/净供价
    detail_agg = {}
    if len(detail_df) > 0:
        for (code, line), g in detail_df.groupby(['法人代码', '产品线']):
            ncost = g['净供价成本']
            detail_agg[(code, line)] = {
                'rev': g['销售收入'].sum(),
                'tcost': g['目标成本'].sum(),
                # 净供价全缺失 → None（否则 sum 出 0.0 会伪造 100% 毛利率）
                'ncost': float(ncost.sum()) if ncost.notna().any() else None,
            }

    summary_rows = []
    for corp_code, params in param_map.items():
        data = has_data[corp_code]

        def line_metrics(tag, target, override):
            """返回 (账面毛利率, 目标毛利率, 调整系数)；无数据/无目标/净供价缺失 → (None, target, None)"""
            if not data[tag] or target is None:
                return None, target, None
            a = detail_agg.get((corp_code, TV_PRODUCT_LINE if tag == 'tv' else AC_PRODUCT_LINE), {})
            rev, tcost, ncost = a.get('rev', 0), a.get('tcost', 0), a.get('ncost')
            book = (rev - ncost) / rev if (rev != 0 and ncost is not None) else None
            coef = (tcost - ncost) / ncost if (ncost not in (None, 0) and ncost) else None
            if override is not None:
                coef = override
            return book, target, coef

        tv_book, tv_target, tv_coef = line_metrics('tv', params['tv_target'], params['tv_override'])
        ac_book, ac_target, ac_coef = line_metrics('ac', params['ac_target'], params['ac_override'])

        ntv = non_tv_agg.get(params['name'])
        ntv_profit = ntv['profit'] if ntv else None
        ntv_rev = ntv['rev'] if ntv else None
        ntv_pct = (ntv_profit / ntv_rev) if (ntv and ntv_profit is not None
                                             and ntv_rev not in (None, 0) and ntv_rev) else None

        summary_rows.append({
            '主责人': params['owner'], '法人代码': corp_code, '法人名称': params['name'],
            '智屏账面毛利率': tv_book, '智屏目标毛利率': tv_target, '智屏调整系数': tv_coef,
            '智屏调整策略': params['tv_strat'],
            '空调账面毛利率': ac_book, '空调目标毛利率': ac_target, '空调调整系数': ac_coef,
            '空调调整策略': params['ac_strat'],
            '非智屏空调毛利': ntv_profit, '非智屏空调收入': ntv_rev, '非智屏空调毛利率': ntv_pct,
            '备注': NON_TV_CHANNEL,
        })

    summary_df = pd.DataFrame(summary_rows, columns=SUMMARY_COLUMNS)

    stats = {
        'detail_rows': len(detail_df),
        'detail_corps': sum(1 for d in has_data.values() if d['tv'] or d['ac']),
        'non_tv_corps': len(non_tv_agg),
        'total_corps': len(param_map),
    }
    return {
        'detail_df': detail_df,
        'summary_df': summary_df,
        'has_data': has_data,
        'non_tv_names': set(non_tv_agg.keys()),
        'stats': stats,
    }
