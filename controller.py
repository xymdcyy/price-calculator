# -*- coding: utf-8 -*-
"""业务编排与状态管理（不依赖 GUI，可脱离界面独立测试）。

- data/settings.json — 4 个输入文件路径记忆（下次打开自动填入）
- data/params.json   — 法人参数持久化（界面编辑自动保存）
- 计算委托 engine.calc，导出委托 engine.writer
"""
import json
import logging
import os

import pandas as pd

from engine import calc, params as params_mod, writer

log = logging.getLogger(__name__)

# 持久化位置：用户目录（打包后 exe 解压目录是临时的，写那里退出即丢）
DATA_DIR = os.path.join(os.path.expanduser('~'), '.tcl_price_calc')
SETTINGS_FILE = os.path.join(DATA_DIR, 'settings.json')
PARAMS_JSON = os.path.join(DATA_DIR, 'params.json')

FILE_KINDS = {
    'sap': 'SAP销售明细',
    'tv_cost': '智屏净供价',
    'ac_cost': '空调净供价',
    'params': '法人参数',
}
NUMERIC_FIELDS = ('智屏目标毛利率', '空调目标毛利率', '智屏调整系数覆盖', '空调调整系数覆盖')


def _clean(v):
    """numpy 标量 / NaN / Timestamp → JSON 安全类型"""
    if v is None:
        return None
    if isinstance(v, float):
        return None if (v != v) else v  # NaN → None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if hasattr(v, 'item'):
        return v.item()
    return v


def _clean_records(df):
    return [{k: _clean(v) for k, v in row.items()} for _, row in df.iterrows()]


class Controller:
    def __init__(self):
        self.files = {}       # kind -> 文件路径
        self.params_df = None  # 当前法人参数 DataFrame
        self.result = None    # calc.compute() 结果
        self.load_settings()
        self.init_params()

    # ── 路径记忆 ──────────────────────────────────────────
    def load_settings(self):
        if os.path.exists(SETTINGS_FILE):
            try:
                with open(SETTINGS_FILE, encoding='utf-8') as f:
                    self.files = json.load(f)
            except Exception:
                self.files = {}

    def save_settings(self):
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(SETTINGS_FILE, 'w', encoding='utf-8') as f:
            json.dump(self.files, f, ensure_ascii=False, indent=2)

    def set_file(self, kind, path):
        if kind not in FILE_KINDS:
            raise ValueError('未知文件类型: %s' % kind)
        if not os.path.exists(path):
            raise ValueError('文件不存在: %s' % path)
        self.files[kind] = path
        self.save_settings()

    def get_files(self):
        return dict(self.files)

    # ── 法人参数 ──────────────────────────────────────────
    def init_params(self):
        """启动时：优先加载界面编辑过的 JSON；损坏/缺失则 None（界面提示导入，不崩溃）"""
        try:
            self.params_df = params_mod.load_params_json(PARAMS_JSON)
        except Exception:
            self.params_df = None

    def import_params(self, path):
        """从 xlsx 导入 → 写 JSON → 更新内存；写盘失败时状态不变（返回 records）"""
        df = params_mod.load_params(path)
        params_mod.save_params_json(df, PARAMS_JSON)  # 先写盘，失败抛错、内存不变
        self.params_df = df
        self.result = None  # 参数已变，旧结果失效
        log.info('导入法人参数: %s (%d 个法人)', path, len(df))
        return _clean_records(df)

    def export_params(self, path):
        if self.params_df is None:
            raise ValueError('当前没有法人参数，请先导入')
        params_mod.save_params_xlsx(self.params_df, path)

    def update_params(self, changes):
        """changes: [{code, field, value}] 批量更新；返回 {records, warnings}。
        有效编辑保存并写盘；无效数字收集进 warnings（不静默丢失）"""
        if self.params_df is None:
            raise ValueError('当前没有法人参数，请先导入')
        df = self.params_df.copy()
        idx = {str(c): i for i, c in enumerate(df['法人代码'].astype(str))}
        warnings = []
        for ch in changes:
            code = str(ch.get('code', '')).strip()
            field = ch.get('field')
            value = ch.get('value')
            if code not in idx or field not in df.columns:
                continue
            i = idx[code]
            if value in (None, ''):
                df.at[i, field] = None
            elif field in NUMERIC_FIELDS:
                try:
                    df.at[i, field] = float(value)
                except (TypeError, ValueError):
                    warnings.append('法人%s %s 不是有效数字，已忽略: %r' % (code, field, value))
                    continue
            else:
                df.at[i, field] = str(value)
        self.params_df = df
        params_mod.save_params_json(df, PARAMS_JSON)
        self.result = None  # 参数已变，旧结果失效（防止导出新旧混用）
        log.info('界面编辑参数 %d 项 (warnings=%d)', len(changes), len(warnings))
        return {'records': _clean_records(df), 'warnings': warnings}

    def get_params(self):
        if self.params_df is None:
            return None
        return _clean_records(self.params_df)

    # ── 计算 ──────────────────────────────────────────────
    def run_compute(self):
        """读 4 个输入 → 计算；返回 stats；异常抛出 ValueError（信息给界面）"""
        missing = [FILE_KINDS[k] for k in ('sap', 'tv_cost', 'ac_cost')
                   if not self.files.get(k)]
        if missing:
            raise ValueError('缺少输入文件: %s' % '、'.join(missing))
        if self.params_df is None:
            raise ValueError('缺少法人参数，请先导入 法人参数.xlsx')
        for k in ('sap', 'tv_cost', 'ac_cost'):
            p = self.files[k]
            if not os.path.exists(p):
                raise ValueError('%s 文件不存在: %s' % (FILE_KINDS[k], p))

        sap = pd.read_excel(self.files['sap'], header=None)
        tv = pd.read_excel(self.files['tv_cost'], header=None)
        ac = pd.read_excel(self.files['ac_cost'], header=None)
        calc.sanity_check(sap, tv, ac)
        log.info('run_compute 开始: SAP %d 行 / 智屏 %d 行 / 空调 %d 行 / 参数 %d 法人',
                 len(sap), len(tv), len(ac), len(self.params_df))
        self.result = calc.compute(sap, tv, ac, self.params_df)
        log.info('run_compute 完成: %s', self.result['stats'])
        return self.result['stats']

    def get_summary(self):
        if self.result is None:
            return None
        return _clean_records(self.result['summary_df'])

    def get_detail(self, code=None):
        """下钻：code=None 返回全部；否则指定法人"""
        if self.result is None:
            return None
        df = self.result['detail_df']
        if code:
            df = df[df['法人代码'] == code]
        return _clean_records(df)

    # ── 导出 ──────────────────────────────────────────────
    def export_excel(self, path):
        if self.result is None:
            raise ValueError('请先测算，再导出 Excel')
        log.info('导出 Excel: %s', path)
        writer.export_excel(
            path, self.files['sap'], self.files['tv_cost'],
            self.files['ac_cost'], self.params_df, self.result)
