# -*- coding: utf-8 -*-
"""输入哨兵测试：正确文件必须通过；拿错文件必须报错（防"静默算错"）。"""
from pathlib import Path

import pandas as pd
import pytest

from engine import calc

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / '示例数据'


def _load():
    sap = pd.read_excel(SAMPLE / 'SAP销售明细_202607.xlsx', header=None)
    tv = pd.read_excel(SAMPLE / '智屏净供价.xlsx', header=None)
    ac = pd.read_excel(SAMPLE / '空调净供价.xlsx', header=None)
    return sap, tv, ac


def test_sanity_passes_on_sample():
    calc.sanity_check(*_load())


def test_sanity_rejects_wrong_file_as_sap():
    sap, tv, ac = _load()
    params = pd.read_excel(SAMPLE / '法人参数.xlsx')  # 列名表，仅 10 列，冒充 SAP
    with pytest.raises(ValueError, match='疑似选错文件'):
        calc.sanity_check(params, tv, ac)


def test_sanity_rejects_wrong_file_as_cost():
    sap, tv, ac = _load()
    params = pd.read_excel(SAMPLE / '法人参数.xlsx', header=None)  # 冒充净供价
    with pytest.raises(ValueError, match='疑似选错文件'):
        calc.sanity_check(sap, params, ac)
