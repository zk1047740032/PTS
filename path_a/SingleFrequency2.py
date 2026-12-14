"""单频测试 2：通过波长设置光栅温度，逐段采集全频宽最大保持曲线。"""

from __future__ import annotations

import math
import os
import shutil
import struct
import sys
import threading
import time
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from typing import Callable, Dict, List, Optional, Tuple

import numpy as np
from PIL import Image, ImageTk
from serial.tools import list_ports

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from core import BaseTestGUI
from core.config import CFG
from path_a.SingleFrequency import DFBLaserController, PeakDetector, SingleFrequency
from utils.theme import (
    COLOR_ACCENT, COLOR_ACCENT_HOVER, COLOR_BG, COLOR_ENTRY_BORDER, COLOR_LOG_ERROR,
    COLOR_TEXT_PRIMARY, COLOR_TEXT_SECONDARY, COLOR_WHITE, FONT_FAMILY, FONT_SIZE_BODY, dpix,
)

BODY = (FONT_FAMILY, FONT_SIZE_BODY)
SMALL = (FONT_FAMILY, 9)
HEADING = (FONT_FAMILY, 11, "bold")
LINE = "#DEE5EF"
TINT = "#EAF1FF"


STOP_HZ = 18_000_000_000
RBW_HZ = 100_000
POLL_S = 0.2
POINT_NAMES = ("中心", "高温", "低温")
Log = Callable[[str], None]
Status = Dict[str, float]


@dataclass(frozen=True)
class ScanSettings:
    """单次测试的参数快照，波长按中心、高温、低温排列。"""

    ip: str
    port: str
    output: str
    wavelengths: Tuple[float, float, float]
    currents: Tuple[int, ...]
    temp_tol: float = 0.05
    current_tol: float = 1
    temp_hold: float = 3
    current_hold: float = 3
    timeout: float = 300
    guard: int = 10
    threshold: float = CFG.single_freq.peak_threshold_db
    prominence: float = 5
    protection: int = 2

    @property
    def mode(self) -> str:
        """返回本次测试模式。"""
        return "粗扫" if len(self.currents) == 1 else "细扫"


class LocalPeakDetector(PeakDetector):
    """单频2按每段迹线的局部背景判峰，沿用原单频的结果保存格式。"""

    def __init__(self, settings: ScanSettings, log: Log = print) -> None:
        super().__init__(settings.threshold, settings.prominence, settings.guard, log)
        if self.guard < 1 or settings.protection < 0:
            raise ValueError("邻域点数须为正整数，保护点数须为非负整数")
        self.protection = settings.protection
        self.side_points = self.guard + self.protection

    def find(self, x: np.ndarray, y_dbm: np.ndarray) -> List[Tuple[float, float, float]]:
        """返回各峰的频率、功率和局部底噪。仅在两侧均有完整参考窗口时判峰。"""
        peaks = []
        radius = self.side_points
        skip = self.protection
        narrow = max(1, self.guard // 2)
        # 显著性仍按原算法比较左右邻域均值，保护点只从底噪样本中排除。
        span = self.guard + 2
        for i in range(radius, len(y_dbm) - radius):
            power = float(y_dbm[i])
            if any(power <= y_dbm[i - j] or power <= y_dbm[i + j] for j in range(1, narrow + 1)):
                continue
            left_mean = float(np.mean(y_dbm[max(0, i - span):i]))
            right_mean = float(np.mean(y_dbm[i + 1:i + span + 1]))
            if power - max(left_mean, right_mean) < self.prom_db:
                continue

            left = y_dbm[i - radius:i - skip]
            right = y_dbm[i + skip + 1:i + radius + 1]
            noise = float((np.median(left) + np.median(right)) / 2)
            if power - noise >= self.thresh_db:
                freq = float(x[i])
                peaks.append((freq, power, noise))
                self.log(f"[峰值检测] 检测到峰值 {freq / 1e9:.4f} GHz，功率 {power:.2f} dBm，"
                         f"局部底噪 {noise:.2f} dBm，高出 {power - noise:.2f} dB")
        return peaks


@dataclass(frozen=True)
class Step:
    """独立最大保持段，point 为波长索引，变流段始终位于中心波长。"""

    current: int
    point: int
    direction: str
    change_current: bool = False


def scan_steps(currents: Tuple[int, ...]) -> List[Step]:
    """生成粗扫 3 段或细扫 12 段，包括细扫末次返回首电流。"""
    steps = []
    for index, current in enumerate(currents):
        for start, end in ((0, 1), (1, 2), (2, 0)):
            steps.append(Step(current, end, f"{POINT_NAMES[start]}至{POINT_NAMES[end]}"))
        if len(currents) == 3:
            next_index = (index + 1) % 3
            steps.append(Step(currents[next_index], 0, f"I{index + 1}至I{next_index + 1}", True))
    return steps


class ScanLaser(DFBLaserController):
    """复用原 DFB 通信，使用设备标定和上下限预检整轮目标。"""

    def _send_frame(
        self, cmd_byte: int, payload: bytes = b"", timeout: Optional[float] = None
    ) -> Optional[bytes]:
        raw = super()._send_frame(cmd_byte, payload, timeout)
        # 设置命令没有约定的应答格式，另用实时查询核实设置值。
        expected = {self.CMD_SYS_INFO: 0xB0, self.CMD_REALTIME: 0xB7}.get(cmd_byte)
        if expected is not None and (
            not raw or raw[2] != self.addr or raw[3] != expected or raw[-2:] != b"\r\n"
        ):
            raise OSError(f"DFB 0x{cmd_byte:02X} 查询无有效应答")
        return raw

    def targets(self, settings: ScanSettings) -> Tuple[int, ...]:
        """读取 0xB0，校验本轮所有设置并返回三个光栅温度（毫摄氏度）。"""
        raw = self._send_frame(self.CMD_SYS_INFO)
        if not raw or len(raw) < 133:
            raise OSError("DFB 系统信息不完整")
        data = raw[5:-4]
        index, offset = struct.unpack_from(">hi", data, 25)
        temp_max, temp_min, current_max, current_min = struct.unpack_from(">HHxHH", data, 95)
        if not index:
            raise ValueError("设备波长标定系数 Wave_T_index 为 0")
        self.log(f"设备范围：{temp_min / 1000:.3f}～{temp_max / 1000:.3f} °C，"
                 f"{current_min}～{current_max} mA")
        for current in settings.currents:
            if not current_min <= current <= current_max:
                raise ValueError(f"电流 {current} mA 超出设备范围")
        targets = []
        for name, wavelength in zip(POINT_NAMES, settings.wavelengths):
            temp = round((round(wavelength * 10000) - offset) * 10000 / index)
            self.log(f"{name}波长 {wavelength:.4f} nm → 光栅温度 {temp / 1000:.3f} °C")
            if not temp_min <= temp <= temp_max:
                raise ValueError(f"{name}波长对应温度 {temp / 1000:.3f} °C 超出设备范围")
            targets.append(temp)
        center, high, low = targets
        if not high > center > low:
            raise ValueError("波长换算后的光栅温度应满足 高温 > 中心 > 低温")
        return tuple(targets)

    def read_status(self) -> Status:
        """读取 DFB 设定和实测工况，查询失败时中断。"""
        status = self._query_realtime()
        if status is None:
            raise OSError("DFB 实时数据不完整")
        return status

    def write_current(self, current: int) -> None:
        """设置电流 1，单位为整数 mA，不写入永久存储。"""
        self._send_frame(self.CMD_SET_CURRENT1, struct.pack(">HB", current, 0))

    def write_temperature(self, temp: int) -> None:
        """下发经波长标定换算的光栅温度，单位为毫摄氏度。"""
        self._send_grating_temperature(temp)


class FullSpanAnalyzer(SingleFrequency):
    """全频宽扫描，通信错误直接交给测试流程处理。"""

    def _sync(self) -> None:
        if self.query("*OPC?").strip() not in ("1", "+1"):
            raise OSError("频谱仪未确认操作完成")

    def configure(self) -> None:
        """关闭平均并设置全频宽和分辨率带宽，核实仪器回读。"""
        self.write(":INITiate:CONTinuous OFF")
        self.write(":ABORt")
        self.write(":AVERage:STATe OFF")
        self.write(":FORMat:DATA ASCii")
        self.write(":SWEep:TIME:AUTO ON")
        self.write(":SENSe:FREQuency:STARt 0")
        self.write(f":SENSe:FREQuency:STOP {STOP_HZ}")
        self.write(f":SENSe:BANDwidth:RESolution {RBW_HZ}")
        self._sync()
        if self.query(":AVERage:STATe?").strip().upper() not in ("0", "+0", "OFF"):
            raise OSError("频谱仪平均功能未关闭")
        for command, expected in (("q_start", 0), ("q_stop", STOP_HZ), ("rbw?", RBW_HZ)):
            query = self.CMD[command].strip()
            actual = float(self.query(query))
            if not math.isclose(actual, expected, abs_tol=1):
                raise ValueError(f"{query} 回读 {actual:g} Hz，要求 {expected:g} Hz")
        self.log("频谱仪已设置 0～18 GHz，RBW 100 kHz，平均关闭")

    def begin_segment(self) -> None:
        """清除上段数据，确认连续最大保持已启动后才允许改变工况。"""
        self.write(":TRACe:MODE MAXHold")
        self.write(":TRACe:CLEar TRACE1")
        self._sync()
        self.write(":INITiate:CONTinuous ON")
        if self.query(":INITiate:CONTinuous?").strip().upper() not in ("1", "+1", "ON"):
            raise OSError("频谱仪未进入连续扫描")
        if not self.query(":TRACe:MODE?").strip().upper().startswith("MAX"):
            raise OSError("频谱仪未进入最大保持")

    def finish_segment(self, side_points: int) -> Tuple[np.ndarray, np.ndarray]:
        """冻结本段并读取真实迹线，拒绝空值、点数错误或无效功率。"""
        self.write(":INITiate:CONTinuous OFF")
        self._sync()
        count = int(float(self.query(self.CMD["sweep_points?"].strip())))
        values = np.asarray(self.sa.query_ascii_values(self.CMD["trace_data"].strip()), dtype=float)
        if values.size != count or count < 2 * side_points + 1:
            raise ValueError(f"迹线点数异常，仪器 {count} 点，读取 {values.size} 点，"
                             f"按邻域和保护点设置至少需要 {2 * side_points + 1} 点")
        if not np.isfinite(values).all() or (np.abs(values) >= 1e30).any():
            raise ValueError("频谱仪返回无效功率数据")
        return np.linspace(0, STOP_HZ, count), values

    def end_scan(self) -> None:
        """清理扫描模式，某条指令失败时仍尝试后续清理。"""
        if self.sa is None:
            return
        for command in (":INITiate:CONTinuous OFF", ":ABORt", ":TRACe:MODE WRITe"):
            try:
                self.write(command)
            except Exception as exc:
                self.log(f"[警告] 频谱仪清理失败 {command}：{exc}")


class ScanStopped(Exception):
    """用户请求结束当前测试。"""


@dataclass(frozen=True)
class PeakScreenshot:
    """一段已保存的出峰截图及图中标注的主峰。"""

    path: Path
    segment: str
    frequency_hz: float
    power_dbm: float


class ScanRunner:
    """按顺序控制两台设备，单个工作线程负责全部读写和收尾。"""

    def __init__(
        self, settings: ScanSettings, stop: threading.Event, pause: threading.Event,
        log: Log, update: Callable[..., None], *, laser: Optional[ScanLaser] = None,
        analyzer: Optional[FullSpanAnalyzer] = None,
    ) -> None:
        self.settings = settings
        self.stop = stop
        self.pause = pause
        self.log = log
        self.update = update
        self.laser = laser or ScanLaser(settings.port, log_func=log)
        self.analyzer = analyzer or FullSpanAnalyzer(settings.ip, CFG.single_freq.sa_timeout_s, log)
        self.detector = LocalPeakDetector(settings, log)
        self.steps = scan_steps(settings.currents)
        self.temperatures: Tuple[int, ...] = ()
        self.screenshots: List[PeakScreenshot] = []
        self.stage = "连接设备"
        self.paused_seconds = 0.0
        self.output = os.path.join(settings.output, settings.mode, datetime.now().strftime("%Y%m%d_%H%M%S_%f"))

    @property
    def hits(self) -> int:
        """同段有多个峰时只保存一张图，计一次出峰。"""
        return len(self.screenshots)

    def _checkpoint(self) -> float:
        """处理暂停和停止，返回扣除暂停时长的单调时间。"""
        if self.pause.is_set():
            started = time.monotonic()
            while self.pause.is_set() and not self.stop.wait(0.05):
                pass
            self.paused_seconds += time.monotonic() - started
        if self.stop.is_set():
            raise ScanStopped
        return time.monotonic() - self.paused_seconds

    def _read(self) -> Status:
        state = self.laser.read_status()
        self.update(
            wave=f"{state['wavelength']:.4f} nm",
            temp=f"{state['grating_temp']:.3f} °C",
            set_temp=f"{state['grating_set_temp']:.3f} °C",
            current=f"{state['actual_current']:.0f} mA",
            set_current=f"{state['set_current']:.0f} mA",
        )
        return state

    def _wait_for_target(self, step: Step, preparing: bool = False) -> Status:
        """核实设置值，连续三次到位后计时，越界重新累计。"""
        cfg = self.settings
        temp = self.temperatures[step.point] / 1000
        hold = cfg.current_hold if step.change_current else cfg.temp_hold
        if preparing:
            hold = 0
        deadline = self._checkpoint() + cfg.timeout
        consecutive = 0
        hold_start = None
        while True:
            poll_start = self._checkpoint()
            state = self._read()
            now = self._checkpoint()
            if state["set_current"] != step.current or state["grating_set_temp"] != temp:
                raise OSError(
                    f"设置回读不符，期望 {step.current} mA / {temp:.3f} °C，"
                    f"回读 {state['set_current']} mA / {state['grating_set_temp']:.3f} °C"
                )
            temp_ok = abs(state["grating_temp"] - temp) <= cfg.temp_tol + 1e-9
            current_ok = abs(state["actual_current"] - step.current) <= cfg.current_tol
            reached = current_ok if step.change_current else temp_ok
            if preparing:
                reached = temp_ok and current_ok
            if not reached:
                if hold_start is not None:
                    self.log("保持期间超出容差，重新等待到位")
                consecutive = 0
                hold_start = None
            if hold_start is None and now >= deadline:
                raise TimeoutError(
                    f"{cfg.timeout:g} 秒内未到位，实测 "
                    f"{state['actual_current']} mA / {state['grating_temp']:.3f} °C"
                )
            if reached:
                consecutive += 1
                if consecutive == 3:
                    hold_start = now
            if hold_start is None:
                self.update(state=f"等待到位  {consecutive}/3", remaining="—")
            else:
                remaining = max(0.0, hold - (now - hold_start))
                self.update(state="已到位", remaining=f"{remaining:.1f} s")
                if remaining <= 1e-9:
                    return state
            self.stop.wait(max(0.0, POLL_S - (now - poll_start)))

    def _measure(self, number: int, step: Step) -> None:
        cfg = self.settings
        wave = cfg.wavelengths[step.point]
        self.stage = f"第 {number}/{len(self.steps)} 段  {step.direction}"
        self.update(stage=self.stage, target=f"{wave:.4f} nm", state="开启最大保持", remaining="—")
        self.log(f"{self.stage}，目标 {step.current} mA / {wave:.4f} nm")
        self.analyzer.begin_segment()
        self._checkpoint()
        if step.change_current:
            self.laser.write_current(step.current)
        else:
            self.laser.write_temperature(self.temperatures[step.point])
        state = self._wait_for_target(step)
        self._checkpoint()
        self.update(state="读取迹线", remaining="—")
        x, y = self.analyzer.finish_segment(self.detector.side_points)
        self._checkpoint()
        peaks = self.detector.find(x, y)
        self._checkpoint()
        if peaks:
            name = (f"{number:02d}_{step.direction}_I{state['actual_current']:.0f}mA"
                    f"_T{state['grating_temp']:.3f}C")
            self.update(state="保存出峰数据")
            _, png, _ = self.detector.save_csv_png(x, y, peaks, self.output, name, rbw_hz=RBW_HZ)
            freq, power, _ = max(peaks, key=lambda peak: peak[1])
            self.screenshots.append(PeakScreenshot(Path(png), f"{number:02d}  {step.direction}", freq, power))
            self.log(f"检测到 {len(peaks)} 个峰，已保存 {name} 的曲线、峰值表和图片")
        else:
            self.log(f"{self.stage} 未出峰")
        self.update(completed=f"{number}/{len(self.steps)}", hits=str(self.hits), progress=number)

    def _restore(self, initial: Status) -> None:
        """独立尝试恢复两项原设定，直接还原波长对应的原光栅设定以免舍入。"""
        self.update(state="恢复原设定", remaining="—")
        original_current = int(initial["set_current"])
        original_temp = round(initial["grating_set_temp"] * 1000)
        self.log(f"尝试恢复原设定 {original_current} mA / {original_temp / 1000:.3f} °C")
        try:
            self.laser.write_current(original_current)
        except Exception as exc:
            self.log(f"[警告] 恢复电流指令失败：{exc}")
        try:
            self.laser.write_temperature(original_temp)
        except Exception as exc:
            self.log(f"[警告] 恢复光栅温度指令失败：{exc}")
        try:
            state = self._read()
            if state["set_current"] != original_current or state["grating_set_temp"] != original_temp / 1000:
                raise OSError("设定值与测试前不一致")
            self.log("原电流和光栅温度设定已回读确认")
        except Exception as exc:
            self.log(f"[警告] 无法确认设备恢复，请检查设备：{exc}")

    def run(self) -> None:
        """执行一轮测试，中断或异常时先停止采集，再恢复原设定。"""
        initial = None
        completed = False
        try:
            self.update(stage=self.stage, state="连接中")
            if self.laser.serial is None or not self.laser.serial.is_open:
                self.laser.open()
            self._checkpoint()
            if self.analyzer.sa is None and not self.analyzer.connect():
                raise OSError("频谱仪连接失败")
            self._checkpoint()
            self.stage = "校验设备参数"
            self.update(stage=self.stage, state="校验中")
            self.temperatures = self.laser.targets(self.settings)
            self.analyzer.configure()
            self._checkpoint()
            os.makedirs(self.output, exist_ok=False)
            self.log(f"本轮输出目录：{self.output}")
            self.stage = "准备首电流和中心波长"
            first = self.settings.currents[0]
            self.update(stage=self.stage, target=f"{self.settings.wavelengths[0]:.4f} nm", state="准备中")
            self.log(f"{self.stage}：{first} mA / {self.settings.wavelengths[0]:.4f} nm")
            before = self._read()
            self._checkpoint()
            initial = before
            self.laser.write_current(first)
            self._checkpoint()
            self.laser.write_temperature(self.temperatures[0])
            self._wait_for_target(Step(first, 0, self.stage), preparing=True)
            for number, step in enumerate(self.steps, 1):
                self._checkpoint()
                self._measure(number, step)
            self._checkpoint()
            completed = True
        finally:
            self.analyzer.end_scan()
            try:
                if initial is not None and not completed:
                    self._restore(initial)
            finally:
                self.analyzer.close()
                self.laser.close()


class FieldError(ValueError):
    """携带对应输入框的参数校验错误。"""

    def __init__(self, key: str, message: str) -> None:
        super().__init__(message)
        self.key = key


class SingleFrequency2GUI(BaseTestGUI):
    """独立单频测试窗口，手动选择粗扫或细扫。"""

    def __init__(self, parent: Optional[tk.Widget] = None) -> None:
        super().__init__(parent, title="单频2")
        self.root.configure(bg=COLOR_BG)
        self.root.option_add("*Font", (FONT_FAMILY, FONT_SIZE_BODY))
        self.pause_flag = threading.Event()
        self.closing = False
        self.scanning = False
        self.analyzer: Optional[FullSpanAnalyzer] = None
        self.laser: Optional[ScanLaser] = None
        self.connect_buttons: Dict[str, tk.Button] = {}
        self.fields: Dict[str, ttk.Entry] = {}
        self.labels: Dict[str, tk.StringVar] = {}
        self._configure_styles()
        self._build_header()
        body = tk.Frame(self.root, bg=COLOR_BG)
        body.pack(fill="both", expand=True, padx=dpix(16), pady=dpix(14))
        body.rowconfigure(0, weight=1)
        body.columnconfigure(1, weight=1, minsize=dpix(493))
        self._build_controls(body)
        self._build_status(body)
        self._set_busy(False)
        self.root.update_idletasks()
        max_width = self.root.winfo_screenwidth() - dpix(24)
        max_height = self.root.winfo_screenheight() - dpix(88)
        width = min(dpix(950), max_width)
        height = min(self.options.winfo_reqheight() + self.header.winfo_reqheight() + dpix(32), max_height)
        self.root.minsize(width, min(dpix(570), max_height))
        x = (self.root.winfo_screenwidth() - width) // 2
        y = max(0, (self.root.winfo_screenheight() - height) // 2 - dpix(25))
        self.root.geometry(f"{width}x{height}+{x}+{y}")
        self.root.protocol("WM_DELETE_WINDOW", self.close)

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")
        for widget in ("TEntry", "TCombobox"):
            padding_x = 3 if widget == "TCombobox" else 7
            style.configure(widget, padding=(dpix(padding_x), dpix(4)), bordercolor=COLOR_ENTRY_BORDER,
                            lightcolor=COLOR_WHITE, darkcolor=COLOR_WHITE, foreground=COLOR_TEXT_PRIMARY,
                            fieldbackground=COLOR_WHITE, arrowsize=dpix(14))
            style.map(widget, bordercolor=[("invalid", COLOR_LOG_ERROR), ("focus", COLOR_ACCENT)],
                      fieldbackground=[("disabled", COLOR_BG)],
                      foreground=[("disabled", COLOR_TEXT_SECONDARY)])
        style.configure("Vertical.TScrollbar", gripcount=0, arrowsize=dpix(12),
                        troughcolor=COLOR_WHITE, background=COLOR_ENTRY_BORDER, borderwidth=0)

    def _build_header(self) -> None:
        self.header = tk.Frame(self.root, bg=COLOR_WHITE, padx=dpix(18), pady=dpix(13))
        self.header.pack(fill="x")
        tk.Frame(self.root, bg=LINE, height=1).pack(fill="x")
        tk.Label(self.header, text="单频2", bg=COLOR_WHITE, fg=COLOR_TEXT_PRIMARY,
                 font=(FONT_FAMILY, 16, "bold")).pack(side="left")
        tk.Frame(self.header, width=1, bg=LINE, height=dpix(20)).pack(side="left", padx=dpix(14))
        tk.Label(self.header, text="0–18 GHz    ·    RBW 100 kHz    ·    最大保持",
                 fg=COLOR_TEXT_SECONDARY, bg=COLOR_WHITE).pack(side="left")

        actions = tk.Frame(self.header, bg=COLOR_WHITE)
        actions.pack(side="right")
        self.state_badge = tk.Label(actions, bg=COLOR_WHITE, font=(FONT_FAMILY, 10, "bold"))
        self.state_badge.pack(side="left", padx=(0, dpix(14)))
        self.coarse = self._button(actions, "粗扫", lambda: self._start(False))
        self.fine = self._button(actions, "细扫", lambda: self._start(True))
        self.pause = self._button(actions, "暂停", self._toggle_pause)
        self.stop = self._button(actions, "停止测试", self._stop)
        for button in (self.coarse, self.fine, self.pause, self.stop):
            button.configure(width=8, pady=dpix(7), font=(FONT_FAMILY, 10, "bold"))
            button.pack(side="left", padx=(dpix(7), 0))

    @staticmethod
    def _button(parent: tk.Widget, text: str, command: Callable[[], None]) -> tk.Button:
        """创建键盘可操作的平面按钮。"""
        return tk.Button(parent, text=text, command=command, bg=TINT, fg=COLOR_ACCENT_HOVER,
                         activebackground="#DCE9FF", activeforeground=COLOR_ACCENT_HOVER,
                         disabledforeground="#8591A3", relief="flat", bd=0, cursor="hand2",
                         padx=dpix(10), pady=dpix(3), font=SMALL)

    @staticmethod
    def _section(parent: tk.Widget, title: str) -> Tuple[tk.Frame, tk.Frame]:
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

    def _field_row(
        self, parent: tk.Widget, fields: List[Tuple[str, str, str]], *, columns: Optional[int] = None,
    ) -> None:
        """紧凑排列输入框，保持时间与对应的温度、电流容差上下对齐。"""
        row = tk.Frame(parent, bg=COLOR_WHITE)
        row.pack(fill="x")
        for column in range(columns or len(fields)):
            row.columnconfigure(2 * column, weight=1, uniform="fields")
            if column:
                row.columnconfigure(2 * column - 1, minsize=dpix(9))
        for column, (key, label, value) in enumerate(fields):
            cell = tk.Frame(row, bg=COLOR_WHITE)
            cell.grid(row=0, column=2 * column, sticky="ew")
            cell.columnconfigure(0, weight=1)
            color = COLOR_TEXT_SECONDARY
            if key == "coarse" or key.startswith("fine"):
                color = "#117D68" if key == "coarse" else COLOR_ACCENT_HOVER
            tk.Label(cell, text=label, bg=COLOR_WHITE, fg=color,
                     font=SMALL, padx=0, pady=0).grid(row=0, column=0, sticky="w", pady=(0, dpix(4)))
            if key == "port":
                entry = ttk.Combobox(cell, width=1, font=BODY)
                self.refresh = self._button(cell, "刷新", self._refresh_ports)
                self.refresh.configure(padx=dpix(2))
                self.refresh.grid(row=1, column=1, padx=(dpix(4), 0), sticky="ns")
            else:
                entry = ttk.Entry(cell, width=1, font=BODY)
            if key in ("ip", "port"):
                button = self._button(cell, "连接", lambda k=key: self._toggle_connection(k))
                button.grid(row=1, column=2 if key == "port" else 1, padx=(dpix(4), 0), sticky="ns")
                self.connect_buttons[key] = button
            if key == "output":
                self.browse = self._button(cell, "浏览", lambda: self.browse_dir(self.fields["output"]))
                self.browse.grid(row=1, column=1, padx=(dpix(6), 0), sticky="ns")
            entry.insert(0, value)
            entry.grid(row=1, column=0, sticky="ew")
            entry.bind("<FocusIn>", self._reveal_field)
            entry.bind("<KeyPress>", lambda event: event.widget.state(["!invalid"]))
            self.fields[key] = entry

    def _build_controls(self, body: tk.Frame) -> None:
        left = tk.Frame(body, bg=COLOR_BG)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, dpix(14)))
        # 固定表单宽度，滚动条出现时由外层布局为它单独留宽。
        self.canvas = tk.Canvas(left, width=dpix(346), height=1, highlightthickness=0, bg=COLOR_BG)
        self.scroll = ttk.Scrollbar(left, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scroll.set, yscrollincrement=1)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.options = tk.Frame(self.canvas, bg=COLOR_BG)
        self.options_window = self.canvas.create_window(0, 0, window=self.options, anchor="nw")
        self.canvas.bind("<Configure>", self._resize_options)
        self.options.bind("<Configure>", self._resize_options)
        self.root.bind("<MouseWheel>", self._wheel)

        connection, _ = self._section(self.options, "设备与输出")
        connection.pack(fill="x")
        self._field_row(connection, [
            ("ip", "频谱仪 IP", CFG.network.single_freq_sa),
            ("port", "DFB 串口", CFG.serial.port_default),
        ])
        self._refresh_ports()
        tk.Frame(connection, bg=COLOR_WHITE, height=dpix(7)).pack()
        self._field_row(connection, [("output", "输出目录", str(CFG.dirs.root / "SingleFrequency2"))])

        scan, header = self._section(self.options, "扫描参数")
        scan.pack(fill="x", pady=(dpix(10), 0))
        tk.Label(header, text="中心 → 高温 → 低温 → 中心", bg=COLOR_WHITE,
                 fg=COLOR_TEXT_SECONDARY, font=SMALL).pack(side="right")
        self._field_row(scan, [(f"wave{i}", f"{name}波长 (nm)", "") for i, name in enumerate(POINT_NAMES)])
        tk.Frame(scan, bg=LINE, height=1).pack(fill="x", pady=dpix(9))
        self._field_row(scan, [
            ("coarse", "粗扫 I (mA)", ""), ("fine1", "细扫 I1 (mA)", ""),
            ("fine2", "细扫 I2 (mA)", ""), ("fine3", "细扫 I3 (mA)", ""),
        ])

        stability, _ = self._section(self.options, "到位与保持")
        stability.pack(fill="x", pady=(dpix(10), 0))
        self._field_row(stability, [
            ("temp_tol", "温度容差 (°C)", "0.05"), ("current_tol", "电流容差 (mA)", "1"),
            ("timeout", "到位超时 (s)", "300"),
        ])
        tk.Frame(stability, bg=COLOR_WHITE, height=dpix(7)).pack()
        self._field_row(stability, [
            ("temp_hold", "温度保持时间 (s)", "3"), ("current_hold", "电流保持时间 (s)", "3"),
        ], columns=3)

        peaks, _ = self._section(self.options, "峰值检测")
        peaks.pack(fill="x", pady=(dpix(10), 0))
        self._field_row(peaks, [
            ("guard", "邻域点数", str(ScanSettings.guard)),
            ("protection", "保护点数", str(ScanSettings.protection)),
            ("threshold", "阈值 (dB)", f"{CFG.single_freq.peak_threshold_db:g}"),
            ("prominence", "显著性 (dB)", f"{ScanSettings.prominence:g}"),
        ])

    def _resize_options(self, event: tk.Event) -> None:
        if event.widget == self.canvas:
            self.canvas.itemconfigure(self.options_window, width=event.width)
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        if self.options.winfo_reqheight() > self.canvas.winfo_height():
            self.scroll.pack(side="right", fill="y")
        else:
            self.scroll.pack_forget()
            self.canvas.yview_moveto(0)

    def _wheel(self, event: tk.Event) -> None:
        if str(event.widget).startswith(str(self.canvas)) and self.scroll.winfo_ismapped():
            self.canvas.yview_scroll(-int(event.delta * dpix(48) / 120), "units")

    def _reveal_field(self, event: tk.Event) -> None:
        """键盘切换输入框时一并显示字段名。"""
        if not self.scroll.winfo_ismapped():
            return
        cell = event.widget.master
        top = cell.winfo_rooty() - self.canvas.winfo_rooty()
        bottom = top + cell.winfo_height() + dpix(10)
        if top < 0:
            self.canvas.yview_scroll(top - dpix(8), "units")
        elif bottom > self.canvas.winfo_height():
            self.canvas.yview_scroll(bottom - self.canvas.winfo_height(), "units")

    def _build_status(self, body: tk.Frame) -> None:
        right = tk.Frame(body, bg=COLOR_BG)
        right.grid(row=0, column=1, sticky="nsew")
        for key in ("mode", "state", "stage", "completed", "hits", "remaining",
                    "target", "wave", "set_temp", "temp", "set_current", "current"):
            self.labels[key] = tk.StringVar(value="—")
        self.labels["mode"].set("")
        self.labels["state"].set("就绪")
        self.labels["stage"].set("等待开始")
        self.labels["hits"].set("0")

        progress, header = self._section(right, "扫描进度")
        progress.pack(fill="x")
        tk.Label(header, textvariable=self.labels["mode"], bg=COLOR_WHITE, fg=COLOR_ACCENT,
                 font=(FONT_FAMILY, 10, "bold")).pack(side="left", padx=dpix(10))
        tk.Label(header, textvariable=self.labels["stage"], bg=COLOR_WHITE,
                 fg=COLOR_TEXT_SECONDARY).pack(side="right")
        self._metrics(progress, [
            ("已完成段数", "completed", ""), ("出峰次数", "hits", ""), ("剩余保持", "remaining", ""),
        ])
        track = tk.Frame(progress, height=dpix(7), bg="#E8EEF7")
        track.pack(fill="x", pady=(dpix(13), dpix(4)))
        self.progress = tk.Frame(track, bg=COLOR_ACCENT)
        self.total_steps = 0

        live, header = self._section(right, "实时参数")
        live.pack(fill="x", pady=dpix(10))
        self.condition = tk.Label(header, bg=COLOR_WHITE, fg=COLOR_ACCENT_HOVER, font=BODY)
        self.condition.pack(side="right")
        self._metrics(live, [
            ("当前波长", "wave", "target"), ("光栅温度", "temp", "set_temp"),
            ("实际电流", "current", "set_current"),
        ])

        logs, header = self._section(right, "运行日志")
        logs.pack(fill="both", expand=True)
        self.copy = self._button(header, "复制日志", self._copy_log)
        self.copy.configure(state="disabled")
        self.copy.pack(side="right")
        tk.Frame(logs, bg=LINE, height=1).pack(fill="x")
        self.log_box = ScrolledText(logs, width=1, height=1, wrap="char", relief="flat", bd=0,
                                    font=BODY, bg=COLOR_WHITE, fg=COLOR_TEXT_PRIMARY,
                                    padx=0, pady=dpix(8), spacing3=dpix(5), state="disabled")
        self.log_box.pack(fill="both", expand=True)
        for tag, color in (("time", "#738197"), ("error", COLOR_LOG_ERROR), ("warning", "#AC620A"),
                           ("peak", "#107757"), ("step", COLOR_ACCENT_HOVER)):
            self.log_box.tag_configure(tag, foreground=color)
        self.log_hint = tk.Label(self.log_box, text="粗扫    1 个电流 · 3 段变温\n细扫    3 个电流 · 9 段变温 + 3 段变流",
                                 justify="left", bg=COLOR_WHITE, fg=COLOR_TEXT_SECONDARY, font=BODY)
        self.log_hint.place(relx=0.5, rely=0.5, anchor="center")

    def _metrics(self, parent: tk.Widget, items: List[Tuple[str, str, str]]) -> None:
        """并排显示读数，实测值与对应的设定值在同一列。"""
        row = tk.Frame(parent, bg=COLOR_WHITE)
        row.pack(fill="x", pady=(dpix(4), dpix(2)))
        for index, (title, key, setting) in enumerate(items):
            row.columnconfigure(index, weight=1, uniform="metric")
            cell = tk.Frame(row, bg=COLOR_WHITE)
            cell.grid(row=0, column=index, sticky="nsew")
            if index:
                tk.Frame(cell, bg=LINE, width=1).pack(side="left", fill="y", padx=(0, dpix(14)))
            tk.Label(cell, text=title, font=SMALL, bg=COLOR_WHITE, fg=COLOR_TEXT_SECONDARY).pack(anchor="w")
            tk.Label(cell, textvariable=self.labels[key], font=("Segoe UI", 15, "bold"),
                     fg=COLOR_ACCENT_HOVER if setting else COLOR_TEXT_PRIMARY,
                     bg=COLOR_WHITE, anchor="w", width=1).pack(fill="x", pady=dpix(2))
            if setting:
                pair = tk.Frame(cell, bg=COLOR_WHITE)
                pair.pack(anchor="w")
                tk.Label(pair, text="目标" if setting == "target" else "设置", font=SMALL,
                         fg=COLOR_TEXT_SECONDARY, bg=COLOR_WHITE).pack(side="left")
                tk.Label(pair, textvariable=self.labels[setting], font=SMALL,
                         fg=COLOR_TEXT_SECONDARY, bg=COLOR_WHITE).pack(side="left", padx=dpix(3))

    def _safe_log_append(self, text: str) -> None:
        """区分时间、步骤、出峰和异常，查看历史时保留滚动位置。"""
        if self.log_hint.winfo_manager():
            self.log_hint.place_forget()
            self.copy.configure(state="normal")
        stamp, _, message = text.partition("] ")
        tag = ""
        if "[错误]" in message or "失败" in message:
            tag = "error"
        elif "[警告]" in message or "超时" in message:
            tag = "warning"
        elif "检测到" in message or "测试完成" in message:
            tag = "peak"
        elif message.startswith(("开始", "第 ")) and "未出峰" not in message:
            tag = "step"
        follow = self.log_box.yview()[1] >= 0.999 or self.log_box.index("end-1c") == "1.0"
        self.log_box.configure(state="normal")
        self.log_box.insert("end", stamp + "]  ", "time")
        self.log_box.insert("end", message, tag)
        self.log_box.configure(state="disabled")
        if follow:
            self.log_box.yview_moveto(1.0)
        print(text, end="")

    def _copy_log(self) -> None:
        self.root.clipboard_clear()
        self.root.clipboard_append(self.log_box.get("1.0", "end-1c"))

    def _refresh_ports(self) -> None:
        try:
            self.fields["port"]["values"] = [port.device for port in list_ports.comports()]
        except OSError as exc:
            messagebox.showerror("串口刷新失败", str(exc), parent=self.root)

    def _settings(self, fine: bool) -> ScanSettings:
        values = {key: widget.get().strip() for key, widget in self.fields.items()}
        for key, label in (("ip", "频谱仪 IP"), ("port", "DFB 串口"), ("output", "输出目录")):
            if not values[key]:
                raise FieldError(key, f"请填写{label}")

        def number(key: str, title: str, positive: bool = False) -> float:
            """解析输入，拒绝非有限数和超出范围的值。"""
            try:
                value = float(values[key])
            except ValueError as exc:
                raise FieldError(key, f"请填写有效的{title}") from exc
            if not math.isfinite(value) or value < 0 or (positive and value == 0):
                raise FieldError(key, f"{title}应为{'正数' if positive else '非负数'}")
            return value

        waves = []
        for i, name in enumerate(POINT_NAMES):
            wavelength = number(f"wave{i}", f"{name}波长", True)
            if round(wavelength, 4) != wavelength:
                raise FieldError(f"wave{i}", f"{name}波长最多保留 4 位小数")
            waves.append(wavelength)
        currents = []
        for key in (("fine1", "fine2", "fine3") if fine else ("coarse",)):
            current = number(key, f"细扫电流 {key[-1]}" if fine else "粗扫电流", True)
            if not current.is_integer() or current > 65535:
                raise FieldError(key, "电流应为 1～65535 的整数（mA）")
            if current in currents:
                raise FieldError(key, "请填写三个不同的细扫电流")
            currents.append(int(current))
        guard = number("guard", "邻域点数", True)
        if not guard.is_integer():
            raise FieldError("guard", "邻域点数必须为正整数")
        protection = number("protection", "保护点数")
        if not protection.is_integer():
            raise FieldError("protection", "保护点数必须为非负整数")
        return ScanSettings(
            ip=values["ip"], port=values["port"], output=os.path.abspath(values["output"]),
            wavelengths=(waves[0], waves[1], waves[2]), currents=tuple(currents),
            temp_tol=number("temp_tol", "温度容差"), current_tol=number("current_tol", "电流容差"),
            temp_hold=number("temp_hold", "温度保持时间"), current_hold=number("current_hold", "电流保持时间"),
            timeout=number("timeout", "到位超时时间", True), guard=int(guard), protection=int(protection),
            threshold=number("threshold", "峰值阈值"), prominence=number("prominence", "邻域显著性"),
        )

    def _toggle_connection(self, key: str) -> None:
        """仅检查选中的设备地址，在后台连接或断开该设备。"""
        if self.closing or (self.worker and self.worker.is_alive()):
            return
        field = self.fields[key]
        address = field.get().strip()
        if not address:
            field.state(["invalid"])
            field.focus_set()
            self.log("[错误] 请填写频谱仪 IP" if key == "ip" else "[错误] 请选择 DFB 串口")
            return
        field.state(["!invalid"])
        self._set_busy(True, scanning=False)
        button = self.connect_buttons[key]
        button.configure(text=button.cget("text") + "中", padx=0)
        self.start_worker(lambda: self._change_connection(key, address))
        self.root.after(100, self._watch_worker)

    def _change_connection(self, key: str, address: str) -> None:
        """验证通信后才保留连接，失败时只释放本次打开的设备。"""
        name = "频谱仪" if key == "ip" else "DFB"
        if (self.analyzer if key == "ip" else self.laser) is not None:
            self._disconnect(key)
            return
        self.log(f"正在连接 {name} {address}…")
        try:
            if key == "ip":
                self.analyzer = FullSpanAnalyzer(address, CFG.single_freq.sa_timeout_s, self.log)
                if not self.analyzer.connect():
                    raise OSError("VXI-11 和 TCP Socket 5025 均不可用")
            else:
                self.laser = ScanLaser(address, log_func=self.log)
                self.laser.open()
                state = self.laser.read_status()
                self.log(f"DFB 通信正常，波长 {state['wavelength']:.4f} nm，"
                         f"光栅温度 {state['grating_temp']:.3f} °C，电流 {state['actual_current']:.0f} mA")
        except Exception as exc:
            self.log(f"[错误] {name} {address} 连接失败：{exc}")
            self._disconnect(key)

    def _disconnect(self, key: str) -> None:
        """释放手动打开的单台设备。"""
        device = self.analyzer if key == "ip" else self.laser
        if device is None:
            return
        name = "频谱仪" if key == "ip" else "DFB"
        try:
            device.close()
            self.log(f"{name} 已断开")
        except Exception as exc:
            self.log(f"[警告] {name}断开失败：{exc}")
        finally:
            if key == "ip":
                self.analyzer = None
            else:
                self.laser = None

    def _set_busy(self, busy: bool, scanning: bool = True) -> None:
        """连接期间可编辑扫描参数，扫描期间锁定所有参数和设备操作。"""
        self.scanning = busy and scanning
        for key, field in self.fields.items():
            locked = self.scanning or (busy and key in self.connect_buttons)
            field.configure(state="disabled" if locked else "normal")
        self.browse.configure(state="disabled" if self.scanning else "normal")
        self.refresh.configure(state="disabled" if busy or self.laser else "normal")
        for key, device in (("ip", self.analyzer), ("port", self.laser)):
            if device is not None:
                self.fields[key].configure(state="disabled")
            self.connect_buttons[key].configure(
                text="断开" if device is not None else "连接", padx=dpix(2),
                bg="#E2F5EF" if device is not None else TINT,
                fg="#117D68" if device is not None else COLOR_ACCENT_HOVER,
                state="disabled" if busy else "normal", cursor="" if busy else "hand2",
            )
        self.pause.configure(text="暂停")
        for button, enabled, color, active in (
            (self.coarse, not busy, "#117D68", "#096A56"),
            (self.fine, not busy, COLOR_ACCENT, COLOR_ACCENT_HOVER),
            (self.pause, self.scanning, "#AB6508", "#8D5105"),
            (self.stop, self.scanning, "#CB3644", "#AE2A35"),
        ):
            button.configure(state="normal" if enabled else "disabled", cursor="hand2" if enabled else "",
                             bg=color if enabled else "#EEF1F6", fg=COLOR_WHITE,
                             activebackground=active, activeforeground=COLOR_WHITE)
        self._show_state()

    def _show_state(self) -> None:
        state = self.labels["state"].get()
        detail = ""
        if state in ("就绪", "已停止", "测试完成", "测试失败"):
            color = {"测试失败": COLOR_LOG_ERROR, "已停止": COLOR_TEXT_SECONDARY}.get(state, "#117D68")
        elif self.stop_flag.is_set() or state == "恢复原设定":
            state, color = "停止中", "#A45D08"
        elif self.pause_flag.is_set():
            state, color = "已暂停", "#A45D08"
        else:
            detail = state
            state, color = "运行中", COLOR_ACCENT_HOVER
        self.state_badge.configure(text=f"●  {state}", fg=color)
        self.condition.configure(text=detail)

    def _update(self, **values: object) -> None:
        def display() -> None:
            """在 Tk 主线程同步状态和进度。"""
            for key, value in values.items():
                if key == "progress":
                    self.progress.place(relwidth=float(value) / self.total_steps, relheight=1)
                else:
                    self.labels[key].set(str(value))
            if "state" in values:
                self._show_state()

        self.root.after(0, display)

    def _start(self, fine: bool) -> None:
        if self.worker and self.worker.is_alive():
            return
        for field in self.fields.values():
            field.state(["!invalid"])
        try:
            settings = self._settings(fine)
        except FieldError as exc:
            field = self.fields[exc.key]
            field.state(["invalid"])
            messagebox.showerror("参数错误", str(exc), parent=self.root)
            field.focus_set()
            field.selection_range(0, "end")
            return
        self.pause_flag.clear()
        # 从这里起由扫描线程统一管理两台设备，测试结束时一并释放。
        runner = ScanRunner(settings, self.stop_flag, self.pause_flag, self.log, self._update,
                            laser=self.laser, analyzer=self.analyzer)
        self.laser = self.analyzer = None
        for label in self.labels.values():
            label.set("—")
        self.labels["mode"].set(settings.mode)
        self.labels["completed"].set(f"0/{len(runner.steps)}")
        self.labels["hits"].set("0")
        self.stop_flag.clear()
        self.labels["state"].set("准备中")
        self._set_busy(True)
        self.total_steps = len(runner.steps)
        self.progress.place_forget()
        self.log(f"开始{settings.mode}，共 {len(runner.steps)} 段")
        self.start_worker(lambda: self._execute(runner))
        self.root.after(100, self._watch_worker, runner)

    def _execute(self, runner: ScanRunner) -> None:
        try:
            runner.run()
        except ScanStopped:
            result = "已停止"
        except Exception as exc:
            result = "测试失败"
            self.log(f"[错误] {runner.stage}：{exc}")
        else:
            result = "测试完成"
        self.log(f"{runner.settings.mode}{result}，出峰 {runner.hits} 次")
        self._update(state=result, remaining="—")

    def _watch_worker(self, runner: Optional[ScanRunner] = None) -> None:
        """扫描线程释放设备后，在主线程集中显示本轮已保存的截图。"""
        if self.worker and self.worker.is_alive():
            self.root.after(100, self._watch_worker, runner)
        elif self.closing:
            self.close()
        else:
            self._set_busy(False)
            if runner is not None and runner.screenshots:
                title = f"单频2 · {runner.settings.mode}{self.labels['state'].get()}"
                PeakPreview(self, title, runner.screenshots)

    def _toggle_pause(self) -> None:
        if self.pause_flag.is_set():
            self.pause_flag.clear()
            self.pause.configure(text="暂停")
            self.log("继续测试")
        else:
            self.pause_flag.set()
            self.pause.configure(text="继续")
            self.log("已暂停，保留当前迹线")
        self._show_state()

    def _stop(self) -> None:
        self.stop_flag.set()
        self._show_state()
        for button in (self.pause, self.stop):
            button.configure(state="disabled", bg="#EEF1F6", cursor="")
        self.log("正在停止，等待设备释放…")

    def close(self) -> None:
        """关闭窗口，扫描中先等待工作线程恢复设置并释放设备。"""
        self.closing = True
        if self.worker and self.worker.is_alive():
            if self.scanning and not self.stop_flag.is_set():
                self._stop()
        elif self.analyzer or self.laser:
            self._set_busy(True, scanning=False)
            self.start_worker(self._disconnect_all)
            self.root.after(100, self._watch_worker)
        else:
            self.root.destroy()

    def _disconnect_all(self) -> None:
        """关窗时释放尚未交给扫描线程的手动连接。"""
        self._disconnect("ip")
        self._disconnect("port")


class PeakPreview(tk.Toplevel):
    """按扫描段切换本轮截图，后台按预览区大小加载当前选中图片。"""

    def __init__(self, app: SingleFrequency2GUI, title: str, images: List[PeakScreenshot]) -> None:
        super().__init__(app.root, bg=COLOR_BG)
        self.images = images
        self.title(f"{title} · 出峰截图（{len(images)} 张）")
        self.transient(app.root)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        width, height = min(dpix(1080), int(sw * 0.94)), min(dpix(590), int(sh * 0.85))
        self.geometry(f"{width}x{height}+{(sw - width) // 2}+{(sh - height) // 2}")
        self.minsize(min(width, dpix(720)), min(height, dpix(360)))
        self.rowconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self._timer: Optional[str] = None
        self._loader: Optional[threading.Thread] = None
        self._photo: Optional[ImageTk.PhotoImage] = None

        left, header = app._section(self, "出峰截图")
        left.grid(row=0, column=0, sticky="ns", padx=dpix(12), pady=dpix(12))
        tk.Label(header, text=f"{len(images)} 张", bg=COLOR_WHITE, fg=COLOR_TEXT_SECONDARY,
                 font=SMALL).pack(side="right")
        self.listbox = tk.Listbox(left, width=18, height=1, font=BODY, exportselection=False,
                                  activestyle="none", bd=0, highlightthickness=0, fg=COLOR_TEXT_PRIMARY,
                                  bg=COLOR_WHITE, selectbackground=COLOR_ACCENT, selectforeground=COLOR_WHITE)
        self.listbox.pack(fill="both", expand=True)
        for item in images:
            self.listbox.insert("end", item.segment)
        self.listbox.selection_set(0)
        self.listbox.bind("<<ListboxSelect>>", self._select)

        right, header = app._section(self, "频谱预览")
        right.grid(row=0, column=1, sticky="nsew", padx=(0, dpix(12)), pady=dpix(12))
        self.peak = tk.Label(header, bg=COLOR_WHITE, fg=COLOR_ACCENT_HOVER, font=BODY)
        self.peak.pack(side="right")
        footer = tk.Frame(right, bg=COLOR_WHITE)
        footer.pack(side="bottom", fill="x", pady=(dpix(8), 0))
        app._button(footer, "关闭", self.destroy).pack(side="right")
        self.save = app._button(footer, "另存选中图片", self._save)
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


if __name__ == "__main__":
    SingleFrequency2GUI().run()
