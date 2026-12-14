"""原单频和单频2共用的出峰截图预览窗口及界面组件。"""

from __future__ import annotations

import shutil
import threading
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable, List, Optional, Tuple

from PIL import Image, ImageTk

from utils.theme import (
    COLOR_ACCENT, COLOR_ACCENT_HOVER, COLOR_BG, COLOR_TEXT_PRIMARY, COLOR_TEXT_SECONDARY,
    COLOR_WHITE, FONT_FAMILY, FONT_SIZE_BODY, dpix,
)

BODY = (FONT_FAMILY, FONT_SIZE_BODY)
SMALL = (FONT_FAMILY, 9)
HEADING = (FONT_FAMILY, 11, "bold")
LINE = "#DEE5EF"
TINT = "#EAF1FF"


@dataclass(frozen=True)
class PeakScreenshot:
    """一段已保存的出峰截图及图中标注的主峰。"""

    path: Path
    segment: str
    frequency_hz: float
    power_dbm: float


def make_button(parent: tk.Widget, text: str, command: Callable[[], None]) -> tk.Button:
    """创建键盘可操作的平面按钮。"""
    return tk.Button(parent, text=text, command=command, bg=TINT, fg=COLOR_ACCENT_HOVER,
                     activebackground="#DCE9FF", activeforeground=COLOR_ACCENT_HOVER,
                     disabledforeground="#8591A3", relief="flat", bd=0, cursor="hand2",
                     padx=dpix(10), pady=dpix(3), font=SMALL)


def make_section(parent: tk.Widget, title: str) -> Tuple[tk.Frame, tk.Frame]:
    """创建白底分区及标题行，标题右侧可放单位或操作。"""
    card = tk.Frame(parent, bg=COLOR_WHITE, highlightbackground=LINE, highlightthickness=1,
                    padx=dpix(15), pady=dpix(11))
    header = tk.Frame(card, bg=COLOR_WHITE)
    header.pack(fill="x", pady=(0, dpix(8)))
    tk.Frame(header, width=dpix(3), height=dpix(14), bg=COLOR_ACCENT).pack(
        side="left", padx=(0, dpix(7)))
    tk.Label(header, text=title, font=HEADING, fg=COLOR_TEXT_PRIMARY,
             bg=COLOR_WHITE, pady=0).pack(side="left")
    return card, header


class PeakPreview(tk.Toplevel):
    """按扫描段切换本轮截图，后台按预览区大小加载当前选中图片。"""

    def __init__(self, parent: tk.Misc, title: str, images: List[PeakScreenshot]) -> None:
        super().__init__(parent, bg=COLOR_BG)
        self.images = images
        self.title(f"{title} · 出峰截图（{len(images)} 张）")
        self.transient(parent)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        width, height = min(dpix(1080), int(sw * 0.94)), min(dpix(590), int(sh * 0.85))
        self.geometry(f"{width}x{height}+{(sw - width) // 2}+{(sh - height) // 2}")
        self.minsize(min(width, dpix(720)), min(height, dpix(360)))
        self.rowconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self._timer: Optional[str] = None
        self._loader: Optional[threading.Thread] = None
        self._photo: Optional[ImageTk.PhotoImage] = None

        left, header = make_section(self, "出峰截图")
        left.grid(row=0, column=0, sticky="ns", padx=dpix(12), pady=dpix(12))
        tk.Label(header, text=f"{len(images)} 张", bg=COLOR_WHITE, fg=COLOR_TEXT_SECONDARY,
                 font=SMALL).pack(side="right")
        self.listbox = tk.Listbox(left, width=19, height=1, font=BODY, exportselection=False,
                                  activestyle="none", bd=0, highlightthickness=0, fg=COLOR_TEXT_PRIMARY,
                                  bg=COLOR_WHITE, selectbackground=COLOR_ACCENT, selectforeground=COLOR_WHITE)
        if len(images) > 12:
            scroll = tk.Scrollbar(left, command=self.listbox.yview)
            scroll.pack(side="right", fill="y")
            self.listbox.configure(yscrollcommand=scroll.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        for item in images:
            self.listbox.insert("end", item.segment)
        self.listbox.selection_set(0)
        self.listbox.bind("<<ListboxSelect>>", self._select)

        right, header = make_section(self, "频谱预览")
        right.grid(row=0, column=1, sticky="nsew", padx=(0, dpix(12)), pady=dpix(12))
        self.peak = tk.Label(header, bg=COLOR_WHITE, fg=COLOR_ACCENT_HOVER, font=BODY)
        self.peak.pack(side="right")
        footer = tk.Frame(right, bg=COLOR_WHITE)
        footer.pack(side="bottom", fill="x", pady=(dpix(8), 0))
        make_button(footer, "关闭", self.destroy).pack(side="right")
        self.save = make_button(footer, "另存选中图片", self._save)
        self.save.pack(side="right", padx=dpix(8))
        self.filename = tk.Label(footer, bg=COLOR_WHITE, fg=COLOR_TEXT_SECONDARY, font=SMALL, anchor="w")
        self.filename.pack(fill="x", expand=True)
        self.preview = tk.Label(right, width=1, height=1, bg=COLOR_WHITE, fg=COLOR_TEXT_SECONDARY, bd=0)
        self.preview.pack(fill="both", expand=True)
        self.preview.bind("<Configure>", self._schedule)
        self.bind("<Escape>", lambda _: self.destroy())
        self._select()
        self.listbox.focus_set()

    def _select(self, event: Optional[tk.Event] = None) -> None:
        indices = self.listbox.curselection()
        if not indices:
            return
        self.current = self.images[indices[0]]
        self.filename.configure(text=self.current.path.name)
        self.peak.configure(text=f"主峰  {self.current.frequency_hz / 1e6:.2f} MHz   ·   "
                                 f"{self.current.power_dbm:.2f} dBm")
        self.preview.configure(image="", text="正在加载截图…")
        self.save.configure(state="disabled")
        self._schedule()

    def _schedule(self, event: Optional[tk.Event] = None) -> None:
        """合并连续切图和缩放事件，避免同一窗口并发解码多张大图。"""
        if self._timer:
            self.after_cancel(self._timer)
        self._timer = self.after(100, self._load)

    def _load(self) -> None:
        if self._loader and self._loader.is_alive():
            self._timer = self.after(40, self._load)
            return
        path = self.current.path
        size = (self.preview.winfo_width(), self.preview.winfo_height())

        def read_image() -> None:
            try:
                with Image.open(path) as image:
                    image.thumbnail(size, Image.LANCZOS)
                    self._thumbnail = image.copy()
            except (OSError, ValueError, Image.DecompressionBombError) as exc:
                self._error = str(exc)

        self._thumbnail: Optional[Image.Image] = None
        self._error = ""
        self._loader = threading.Thread(target=read_image, daemon=True)
        self._loader.start()
        self._timer = self.after(40, self._display)

    def _display(self) -> None:
        if self._loader and self._loader.is_alive():
            self._timer = self.after(40, self._display)
            return
        self._timer = None
        if self._thumbnail is None:
            self.preview.configure(image="", text=f"截图读取失败\n{self._error}",
                                   wraplength=self.preview.winfo_width())
            self.save.configure(state="disabled")
            return
        self._photo = ImageTk.PhotoImage(self._thumbnail, master=self)
        self._thumbnail = None
        self.preview.configure(image=self._photo, text="")
        self.save.configure(state="normal")

    def _save(self) -> None:
        """另存原始 PNG，预览缩放不影响导出分辨率。"""
        source = self.current.path
        target = filedialog.asksaveasfilename(parent=self, title="另存选中图片", initialfile=source.name,
                                             defaultextension=".png", filetypes=[("PNG 图片", "*.png")])
        if target:
            try:
                shutil.copyfile(source, target)
            except shutil.SameFileError:
                return
            except OSError as exc:
                messagebox.showerror("另存失败", str(exc), parent=self)

    def destroy(self) -> None:
        """关窗时撤销未执行的预览回调。"""
        if self._timer:
            self.after_cancel(self._timer)
        super().destroy()
