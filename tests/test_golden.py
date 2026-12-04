# -*- coding: utf-8 -*-
"""golden 回归测试：calc.compute() 输出必须与 tests/golden.json 快照逐行全列一致。

- 容差 1e-6（AGENTS.md 第五节口径）
- None/NaN 语义等价（两边都视为"无有效值"）
- 快照基准：v1.0.0，已与原始手工表逐格验证
- 有意变更口径 → `uv run python -m tests.gen_golden` 重建快照，并人工核对 diff
"""
import json
from pathlib import Path

import pandas as pd
import pytest

from engine import calc, params as params_mod

ROOT = Path(__file__).resolve().parent.parent
SNAP = json.loads((ROOT / 'tests' / 'golden.json').read_text(encoding='utf-8'))
TOL = 1e-6


@pytest.fixture(scope='module')
def result():
    sap = pd.read_excel(ROOT / '示例数据' / 'SAP销售明细_202607.xlsx', header=None)
    tv = pd.read_excel(ROOT / '示例数据' / '智屏净供价.xlsx', header=None)
    ac = pd.read_excel(ROOT / '示例数据' / '空调净供价.xlsx', header=None)
    pdf = params_mod.load_params(str(ROOT / '示例数据' / '法人参数.xlsx'))
    return calc.compute(sap, tv, ac, pdf)


def assert_record_equal(actual, expected, where):
    """单条记录对比：数值容差 1e-6；None ↔ NaN 等价；字符串精确相等。"""
    assert set(actual) == set(expected), '%s: 列集合不一致' % where
    for k, exp in expected.items():
        act = actual[k]
        if exp is None:
            assert act is None or (isinstance(act, float) and act != act), \
                '%s.%s: 期望空值, 实际 %r' % (where, k, act)
        elif isinstance(exp, (int, float)):
            assert act is not None and act == act, \
                '%s.%s: 期望 %r, 实际空值' % (where, k, exp)
            assert abs(float(act) - float(exp)) <= TOL, \
                '%s.%s: 期望 %r, 实际 %r (超容差 %g)' % (where, k, exp, act, TOL)
        else:
            assert act == exp, '%s.%s: 期望 %r, 实际 %r' % (where, k, exp, act)


def test_detail_columns(result):
    assert result['detail_df'].columns.tolist() == SNAP['columns']['detail']


def test_summary_columns(result):
    assert result['summary_df'].columns.tolist() == SNAP['columns']['summary']


def test_detail_rows(result):
    snap_rows = SNAP['detail']
    assert len(result['detail_df']) == len(snap_rows), \
        '明细行数不一致: 实际 %d, 快照 %d' % (len(result['detail_df']), len(snap_rows))
    actual = [{k: v for k, v in row.items()} for _, row in result['detail_df'].iterrows()]
    for i, (act, exp) in enumerate(zip(actual, snap_rows)):
        assert_record_equal(act, exp, 'detail[%d]' % i)


def test_summary_rows(result):
    snap_rows = SNAP['summary']
    assert len(result['summary_df']) == len(snap_rows), \
        '汇总行数不一致: 实际 %d, 快照 %d' % (len(result['summary_df']), len(snap_rows))
    actual = [{k: v for k, v in row.items()} for _, row in result['summary_df'].iterrows()]
    for i, (act, exp) in enumerate(zip(actual, snap_rows)):
        assert_record_equal(act, exp, 'summary[%d]' % i)


def test_stats(result):
    assert result['stats'] == SNAP['stats'], \
        'stats 不一致: 实际 %r, 快照 %r' % (result['stats'], SNAP['stats'])
