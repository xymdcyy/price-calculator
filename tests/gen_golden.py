# -*- coding: utf-8 -*-
"""golden 快照生成器：用 示例数据/ 四个输入跑 calc.compute()，输出写入 tests/golden.json。

快照基准：v1.0.0 输出（口径已与原始手工表逐格验证，见 AGENTS.md 第五节）。
**只有有意变更计算口径时才允许重建快照**，重建后必须人工核对 git diff
golden.json 的变化是否与预期一致：
    uv run python -m tests.gen_golden
"""
import json
from pathlib import Path

import pandas as pd

from engine import calc, params as params_mod

ROOT = Path(__file__).resolve().parent.parent
SNAP = ROOT / 'tests' / 'golden.json'


def clean(v):
    """NaN → None，numpy 标量 → Python 标量，保证 JSON 干净。"""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if hasattr(v, 'item'):
        return v.item()
    return v


def main():
    sap = pd.read_excel(ROOT / '示例数据' / 'SAP销售明细_202607.xlsx', header=None)
    tv = pd.read_excel(ROOT / '示例数据' / '智屏净供价.xlsx', header=None)
    ac = pd.read_excel(ROOT / '示例数据' / '空调净供价.xlsx', header=None)
    pdf = params_mod.load_params(str(ROOT / '示例数据' / '法人参数.xlsx'))

    res = calc.compute(sap, tv, ac, pdf)
    snap = {
        'columns': {
            'detail': res['detail_df'].columns.tolist(),
            'summary': res['summary_df'].columns.tolist(),
        },
        'detail': [
            {k: clean(v) for k, v in row.items()}
            for _, row in res['detail_df'].iterrows()
        ],
        'summary': [
            {k: clean(v) for k, v in row.items()}
            for _, row in res['summary_df'].iterrows()
        ],
        'stats': res['stats'],
    }
    SNAP.write_text(json.dumps(snap, ensure_ascii=False, indent=1), encoding='utf-8')
    print('快照已写入 %s: detail=%d 行, summary=%d 行, stats=%s' % (
        SNAP, len(snap['detail']), len(snap['summary']), snap['stats']))


if __name__ == '__main__':
    main()
