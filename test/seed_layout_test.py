"""离线验证种子参数弹窗在不同 Tk 缩放和可用屏幕高度下的布局。"""
from __future__ import annotations

import sys
import tkinter as tk
from pathlib import Path
from tkinter import ttk
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from utils import theme, window_layout
from utils.seed_value import SeedParamsPanel


def check_layout(root: tk.Tk, scale: float, screen_width: int, screen_height: int) -> None:
    """模拟任务栏和系统缩放，验证按钮、长错误消息和末行均可访问。"""
    root.tk.call("tk", "scaling", scale * 96 / 72)
    work_bottom = screen_height - theme.dpix(40)
    area = (0, 0, screen_width, work_bottom)
    dialog = tk.Toplevel(root)
    dialog.withdraw()
    dialog.attributes("-alpha", 0)
    dialog.transient(root)
    panel = SeedParamsPanel(dialog)
    with patch.object(window_layout, "_work_area", return_value=area):
        window_layout.fit_dialog(dialog, root, theme.dpix(330))
    dialog.deiconify()
    dialog.update()
    assert dialog.winfo_y() >= 0 and dialog.winfo_x() >= 0
    assert dialog.winfo_rooty() + dialog.winfo_height() <= work_bottom
    assert dialog.winfo_rootx() + dialog.winfo_width() <= screen_width
    footer, viewport = dialog.winfo_children()
    canvas, scrollbar = viewport.winfo_children()
    content = canvas.winfo_children()[0]
    assert canvas.winfo_width() >= content.winfo_reqwidth()
    assert bool(scrollbar.winfo_ismapped()) == (canvas.winfo_height() < content.winfo_reqheight())
    if screen_height >= 1440:
        assert not scrollbar.winfo_ismapped()

    panel._on_query_failed("串口连接失败" * 8)
    dialog.update()
    for widget in (panel.btn_query, panel.error_label):
        assert widget.winfo_ismapped() and widget.winfo_width() == widget.winfo_reqwidth()
    panel._on_query_success({}, {"actual_current": 123.4})
    panel._record_hint.set("记录成功")
    dialog.geometry(f"{dialog.winfo_width()}x{theme.dpix(240)}")
    dialog.update()
    assert scrollbar.winfo_ismapped()
    canvas.event_generate("<MouseWheel>", delta=-120)
    dialog.update()
    assert canvas.yview()[0] > 0
    canvas.yview_moveto(1)
    dialog.update()
    assert content.winfo_rooty() + content.winfo_height() <= canvas.winfo_rooty() + canvas.winfo_height()
    buttons = [child for child in footer.winfo_children() if isinstance(child, tk.Button)]
    assert {button.cget("text") for button in buttons} == {"记录", "关闭"}
    for child in footer.winfo_children():
        assert child.winfo_ismapped()
        assert child.winfo_width() >= child.winfo_reqwidth()
        assert child.winfo_height() >= child.winfo_reqheight()
        assert child.winfo_rooty() + child.winfo_height() <= dialog.winfo_rooty() + dialog.winfo_height()
    dialog.destroy()
    print(f"{screen_width}x{screen_height} @ {scale:.0%} OK")


def main() -> None:
    """使用透明窗口测试布局，不打开串口或写入记录。"""
    root = tk.Tk()
    root.attributes("-alpha", 0)
    root.geometry("600x400+1100+500")
    ttk.Style().theme_use("clam")
    root.update()
    try:
        for scale in (1, 1.25, 1.5, 1.75, 2):
            with patch.object(theme, "_SCALE", scale):
                for width, height in ((1366, 768), (1920, 1080), (2560, 1440)):
                    check_layout(root, scale, width, height)
    finally:
        root.destroy()


if __name__ == "__main__":
    main()
