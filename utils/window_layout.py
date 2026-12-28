"""根据控件所需尺寸和父窗口所在屏幕的工作区放置弹窗。"""
from __future__ import annotations

import ctypes
import os
import tkinter as tk
from ctypes import wintypes
from typing import Tuple

from utils.theme import dpix


class _MonitorInfo(ctypes.Structure):
    """Windows MONITORINFO，工作区不包含任务栏。"""

    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("rcMonitor", wintypes.RECT),
        ("rcWork", wintypes.RECT),
        ("dwFlags", wintypes.DWORD),
    ]


def _work_area(parent: tk.Misc) -> Tuple[int, int, int, int]:
    """返回父窗口所在显示器可用区域的左、上、右、下坐标。"""
    if os.name == "nt":
        user32 = ctypes.windll.user32
        monitor_from_window = user32.MonitorFromWindow
        monitor_from_window.argtypes = [wintypes.HWND, wintypes.DWORD]
        monitor_from_window.restype = wintypes.HANDLE
        monitor = monitor_from_window(parent.winfo_id(), 2)  # MONITOR_DEFAULTTONEAREST
        info = _MonitorInfo()
        info.cbSize = ctypes.sizeof(info)
        if user32.GetMonitorInfoW(wintypes.HANDLE(monitor), ctypes.byref(info)):
            rect = info.rcWork
            return rect.left, rect.top, rect.right, rect.bottom

    return 0, 0, parent.winfo_screenwidth(), parent.winfo_screenheight() - dpix(48)


def fit_dialog(dialog: tk.Toplevel, parent: tk.Misc, preferred_width: int) -> None:
    """布局完成后按内容定尺寸，优先在父窗口居中，超出工作区时限制大小和位置。"""
    dialog.update_idletasks()
    left, top, right, bottom = _work_area(parent)
    # Tk geometry 指定客户区大小，但位置从窗口外框左上角算起。
    if os.name == "nt":
        metric = ctypes.windll.user32.GetSystemMetrics
        frame = metric(32) + metric(92)  # SM_CXSIZEFRAME + SM_CXPADDEDBORDER
        caption = metric(4)  # SM_CYCAPTION
    else:
        frame, caption = dpix(8), dpix(32)
    margin = dpix(6)
    max_width = max(1, right - left - 2 * (margin + frame))
    max_height = max(1, bottom - top - 2 * (margin + frame) - caption)
    width = min(max_width, max(preferred_width, dialog.winfo_reqwidth()))
    height = min(max_height, dialog.winfo_reqheight())
    dialog.minsize(width, min(height, dpix(240)))

    x = parent.winfo_rootx() + (parent.winfo_width() - width) // 2 - frame
    y = parent.winfo_rooty() + (parent.winfo_height() - height) // 2 - frame - caption
    x = max(left + margin, min(x, left + margin + max_width - width))
    y = max(top + margin, min(y, top + margin + max_height - height))
    dialog.geometry(f"{width}x{height}+{x}+{y}")
