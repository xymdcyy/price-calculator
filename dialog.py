# -*- coding: utf-8 -*-
"""Windows 原生文件对话框（ctypes 实现）。

背景：pywebview 的 create_file_dialog 跨后端不可靠——edgechromium 后端未实现
（AttributeError），winforms 后端对线程敏感且打包后行为不一致。此模块用
Win32 的 GetOpenFileNameW / GetSaveFileNameW 直接实现，零依赖、必然可用。

仅适用于 Windows（本应用为 Windows 打包分发）。
"""
import ctypes
import os
from ctypes import wintypes

comdlg32 = ctypes.windll.comdlg32

OFN_FILEMUSTEXIST = 0x00001000
OFN_PATHMUSTEXIST = 0x00000800
OFN_OVERWRITEPROMPT = 0x00000002
OFN_HIDEREADONLY = 0x00000004
OFN_EXPLORER = 0x00080000
OFN_NOCHANGEDIR = 0x00000008


class OPENFILENAMEW(ctypes.Structure):
    _fields_ = [
        ('lStructSize', wintypes.DWORD),
        ('hwndOwner', wintypes.HWND),
        ('hInstance', wintypes.HINSTANCE),
        ('lpstrFilter', wintypes.LPCWSTR),
        ('lpstrCustomFilter', wintypes.LPWSTR),
        ('nMaxCustFilter', wintypes.DWORD),
        ('nFilterIndex', wintypes.DWORD),
        # lpstrFile 用 POINTER(c_wchar) 而非 LPWSTR：LPWSTR 字段赋值会把
        # c_wchar_p 实例转成 str（指针丢失），对话框无法写回路径
        ('lpstrFile', ctypes.POINTER(ctypes.c_wchar)),
        ('nMaxFile', wintypes.DWORD),
        ('lpstrFileTitle', wintypes.LPWSTR),
        ('nMaxFileTitle', wintypes.DWORD),
        ('lpstrInitialDir', wintypes.LPCWSTR),
        ('lpstrTitle', wintypes.LPCWSTR),
        ('Flags', wintypes.DWORD),
        ('nFileOffset', wintypes.WORD),
        ('nFileExtension', wintypes.WORD),
        ('lpstrDefExt', wintypes.LPCWSTR),
        ('lCustData', wintypes.LPARAM),
        ('lpfnHook', wintypes.LPVOID),
        ('lpTemplateName', wintypes.LPCWSTR),
        ('pvReserved', wintypes.LPVOID),
        ('dwReserved', wintypes.DWORD),
        ('flagsEx', wintypes.DWORD),
    ]


def _filter_string(patterns):
    """patterns: [('描述', '*.xlsx'), ...] → Win32 过滤器字符串（双 null 结尾）"""
    parts = []
    for desc, ext in patterns:
        parts.append('%s (%s)\0%s' % (desc, ext, ext))
    return '\0'.join(parts) + '\0\0'  # 结尾双 null（列表结束标记）


def _openfn(title, patterns, initial_dir, buf):
    """构造 OPENFILENAMEW；buf 为 create_unicode_buffer（接收路径），
    直接赋给 POINTER(c_wchar) 字段（数组可隐式转指针，避免 LPWSTR 转 str 丢指针）"""
    ofn = OPENFILENAMEW()
    ofn.lStructSize = ctypes.sizeof(OPENFILENAMEW)
    ofn.lpstrFilter = _filter_string(patterns)
    ofn.lpstrFile = buf
    ofn.nMaxFile = len(buf)
    ofn.lpstrTitle = title
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_EXPLORER | OFN_NOCHANGEDIR
    if initial_dir:
        ofn.lpstrInitialDir = initial_dir
    return ofn


def open_file(title, patterns, initial_dir=None):
    """打开文件选择对话框，返回路径；取消返回 None"""
    if not initial_dir:
        initial_dir = os.environ.get('HOMEPATH') or os.getcwd()
    buf = ctypes.create_unicode_buffer(4096)
    ofn = _openfn(title, patterns, initial_dir, buf)
    comdlg32.GetOpenFileNameW.argtypes = [ctypes.POINTER(OPENFILENAMEW)]
    if comdlg32.GetOpenFileNameW(ctypes.byref(ofn)):
        return buf.value
    return None


def save_file(title, default_name, patterns, initial_dir=None):
    """保存文件对话框，返回路径（自动补 .xlsx）；取消返回 None"""
    if not initial_dir:
        initial_dir = os.environ.get('HOMEPATH') or os.getcwd()
    buf = ctypes.create_unicode_buffer(4096)
    buf.value = default_name or ''
    ofn = _openfn(title, patterns, initial_dir, buf)
    ofn.lpstrDefExt = 'xlsx'
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_EXPLORER | OFN_NOCHANGEDIR
    comdlg32.GetSaveFileNameW.argtypes = [ctypes.POINTER(OPENFILENAMEW)]
    if comdlg32.GetSaveFileNameW(ctypes.byref(ofn)):
        return buf.value
    return None
