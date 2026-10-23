# -*- coding: utf-8 -*-
"""法人价格测算工具 (pywebview) — 入口 + JS 桥接层

业务层 controller/engine 不依赖 GUI；界面为 web/ 前端。
"""
import ctypes
import json
import logging
import os
import sys
from ctypes import wintypes

import webview

from controller import Controller, FILE_KINDS
import dialog

LOG_FILE = os.path.join(os.path.expanduser('~'), '.tcl_price_calc', 'app.log')


def setup_logging():
    """诊断日志：写入 ~/.tcl_price_calc/app.log（打包 exe 无控制台，问题排查靠它）"""
    os.makedirs(os.path.dirname(LOG_FILE), exist_ok=True)
    logging.basicConfig(
        filename=LOG_FILE, level=logging.DEBUG,
        format='%(asctime)s %(levelname)s %(name)s: %(message)s',
        encoding='utf-8')
    logging.getLogger('pywebview').setLevel(logging.DEBUG)
    logging.getLogger('webview').setLevel(logging.DEBUG)
    logging.getLogger(__name__).setLevel(logging.DEBUG)
    logging.getLogger(__name__).info('应用启动')


def resource_path(rel):
    """定位打包资源：PyInstaller --onefile 下解压到 _MEIPASS，开发时用脚本目录。"""
    base = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, rel)


class Api:
    """JS 可调用桥接层。所有方法返回 JSON 安全结构。"""

    def __init__(self, ctrl):
        # ⚠️ 必须下划线开头：pywebview 枚举 js_api 时会递归进入所有公有属性，
        # ctrl 内含 DataFrame（.T 每次返回新对象）会无限递归，阻塞 api 注入
        self._ctrl = ctrl
        self._window = None

    def _ok(self, **kw):
        return {'ok': True, **kw}

    def _err(self, e):
        return {'ok': False, 'error': str(e)}

    def _open_file(self, kind):
        """打开文件选择框（Win32 原生对话框，仅 .xlsx），返回路径或 None"""
        title = '选择%s' % FILE_KINDS[kind]
        initial_dir = None
        cur = self._ctrl.get_files().get(kind)
        if cur:
            initial_dir = os.path.dirname(cur)
        return dialog.open_file(
            title,
            [('Excel 工作簿', '*.xlsx'), ('所有文件', '*.*')],
            initial_dir=initial_dir)

    def _save_dialog(self, default_name):
        return dialog.save_file(
            '保存文件', default_name,
            [('Excel 工作簿', '*.xlsx'), ('所有文件', '*.*')])

    # ── 状态 ──────────────────────────────────────────────
    def get_state(self):
        """界面启动时拉取：文件路径记忆 + 是否有参数"""
        return self._ok(
            files=self._ctrl.get_files(),
            has_params=self._ctrl.params_df is not None,
            file_kinds=FILE_KINDS,
        )

    def choose_file(self, kind):
        """选择并记忆一个输入文件；法人参数槽同时导入文件内容（与「导入 xlsx」等价）"""
        try:
            path = self._open_file(kind)
            logging.getLogger(__name__).info('choose_file(%s) -> %r', kind, path)
            if not path:
                return self._ok(path=None)
            self._ctrl.set_file(kind, path)
            if kind == 'params':
                records = self._ctrl.import_params(path)  # 内容同步加载
                return self._ok(path=path, records=records)
            return self._ok(path=path)
        except Exception as e:
            logging.getLogger(__name__).exception('choose_file(%s) 失败', kind)
            return self._err(e)

    # ── 法人参数 ──────────────────────────────────────────
    def get_params(self):
        try:
            records = self._ctrl.get_params()
            return self._ok(records=records)
        except Exception as e:
            return self._err(e)

    def import_params(self):
        """从 xlsx 导入法人参数"""
        try:
            path = self._open_file('params')
            if not path:
                return self._ok(cancelled=True)
            records = self._ctrl.import_params(path)
            return self._ok(records=records, path=path)
        except Exception as e:
            return self._err(e)

    def export_params(self):
        """导出当前法人参数为 xlsx"""
        try:
            path = self._save_dialog('法人参数.xlsx')
            if not path:
                return self._ok(cancelled=True)
            self._ctrl.export_params(path)
            return self._ok(path=path)
        except Exception as e:
            return self._err(e)

    def update_params(self, changes):
        """界面批量编辑保存 changes: [{code, field, value}]；返回 {records, warnings}"""
        try:
            res = self._ctrl.update_params(changes)
            return self._ok(records=res['records'], warnings=res['warnings'])
        except Exception as e:
            return self._err(e)

    # ── 测算 ──────────────────────────────────────────────
    def run_compute(self):
        try:
            stats = self._ctrl.run_compute()
            return self._ok(stats=stats)
        except Exception as e:
            return self._err(e)

    def get_summary(self):
        try:
            return self._ok(records=self._ctrl.get_summary())
        except Exception as e:
            return self._err(e)

    def get_detail(self, code=None):
        try:
            return self._ok(records=self._ctrl.get_detail(code))
        except Exception as e:
            return self._err(e)

    def export_excel(self):
        try:
            path = self._save_dialog('法人价格测算_输出.xlsx')
            if not path:
                return self._ok(cancelled=True)
            self._ctrl.export_excel(path)
            return self._ok(path=path)
        except Exception as e:
            return self._err(e)


# ── 窗口几何记忆 ──────────────────────────────────────────
CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".tcl_price_calc.json")


def _load_window_geometry():
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg = json.load(f)
        keys = ("x", "y", "width", "height")
        # 校验类型 + 坐标范围：最小化时 GetWindowRect 返回 -32000（离屏），忽略该次记忆
        if (isinstance(cfg, dict) and all(isinstance(cfg.get(k), int) for k in keys)
                and cfg["x"] > -30000 and cfg["y"] > -30000
                and 200 <= cfg["width"] <= 8000 and 200 <= cfg["height"] <= 8000):
            return cfg
    except Exception:
        pass
    return None


def _save_window_geometry(window):
    try:
        try:
            hwnd = int(window.native)
        except (TypeError, ValueError):
            hwnd = window.native.Handle.ToInt32()
        rect = wintypes.RECT()
        if ctypes.windll.user32.GetWindowRect(hwnd, ctypes.byref(rect)):
            cfg = {
                "x": rect.left, "y": rect.top,
                "width": rect.right - rect.left,
                "height": rect.bottom - rect.top,
            }
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(cfg, f)
    except Exception:
        pass


def main():
    setup_logging()
    log = logging.getLogger(__name__)
    log.info('=== 区域法人价格测算 启动 ===')
    ctrl = Controller()
    api = Api(ctrl)

    cfg = _load_window_geometry()
    common = dict(js_api=api, min_size=(1100, 720))
    if cfg:
        window = webview.create_window(
            "区域法人价格测算", resource_path(os.path.join("web", "index.html")),
            x=cfg["x"], y=cfg["y"], width=cfg["width"], height=cfg["height"], **common)
    else:
        window = webview.create_window(
            "区域法人价格测算", resource_path(os.path.join("web", "index.html")),
            width=1280, height=840, **common)
    api._window = window

    def _on_closing():
        _save_window_geometry(window)
    window.events.closing += _on_closing

    def _log_runtime():
        for w in webview.windows:
            log.info('运行时后端: %s (module=%s)', w.gui.__class__.__name__,
                     w.gui.__class__.__module__)
    webview.start(_log_runtime)


if __name__ == "__main__":
    main()
