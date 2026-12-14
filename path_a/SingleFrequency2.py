"""单频测试 2：通过波长设置光栅温度，逐段采集全频宽最大保持曲线。"""

from __future__ import annotations

import math
import os
import struct
import sys
import threading
import time
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from typing import Callable, Dict, List, Optional, Tuple

import numpy as np
from serial.tools import list_ports

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from core import BaseTestGUI
from core.config import CFG
from path_a.SingleFrequency import DFBLaserController, PeakDetector, SingleFrequency
from utils.theme import (
    COLOR_ACCENT, COLOR_BG, COLOR_LOG_ERROR, COLOR_SUCCESS, COLOR_WARNING,
    COLOR_WHITE, FONT_FAMILY, FONT_SIZE_BODY, dpix,
)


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
    threshold: float = 3
    prominence: float = 5

    @property
    def mode(self) -> str:
        """返回本次测试模式。"""
        return "粗扫" if len(self.currents) == 1 else "细扫"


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

    def finish_segment(self, guard: int) -> Tuple[np.ndarray, np.ndarray]:
        """冻结本段并读取真实迹线，拒绝空值、点数错误或无效功率。"""
        self.write(":INITiate:CONTinuous OFF")
        self._sync()
        count = int(float(self.query(self.CMD["sweep_points?"].strip())))
        values = np.asarray(self.sa.query_ascii_values(self.CMD["trace_data"].strip()), dtype=float)
        if values.size != count or count < 2 * guard + 1:
            raise ValueError(f"迹线点数异常，仪器 {count} 点，读取 {values.size} 点，邻域 {guard} 点")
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


class ScanRunner:
    """按顺序控制两台设备，单个工作线程负责全部读写和收尾。"""

    def __init__(
        self, settings: ScanSettings, stop: threading.Event, pause: threading.Event,
        log: Log, update: Callable[..., None],
    ) -> None:
        self.settings = settings
        self.stop = stop
        self.pause = pause
        self.log = log
        self.update = update
        self.laser = ScanLaser(settings.port, log_func=log)
        self.analyzer = FullSpanAnalyzer(settings.ip, CFG.single_freq.sa_timeout_s, log)
        self.detector = PeakDetector(settings.threshold, settings.prominence, settings.guard, log)
        self.steps = scan_steps(settings.currents)
        self.temperatures: Tuple[int, ...] = ()
        self.hits = 0
        self.stage = "连接设备"
        self.paused_seconds = 0.0
        self.output = os.path.join(settings.output, settings.mode, datetime.now().strftime("%Y%m%d_%H%M%S_%f"))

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
        x, y = self.analyzer.finish_segment(cfg.guard)
        self._checkpoint()
        peaks = self.detector.find(x, y)
        self._checkpoint()
        if peaks:
            name = (f"{number:02d}_{step.direction}_I{state['actual_current']:.0f}mA"
                    f"_T{state['grating_temp']:.3f}C")
            self.update(state="保存出峰数据")
            self.detector.save_csv_png(x, y, peaks, self.output, name, rbw_hz=RBW_HZ)
            self.hits += 1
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
            self.laser.open()
            self._checkpoint()
            if not self.analyzer.connect():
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


class SingleFrequency2GUI(BaseTestGUI):
    """独立单频测试窗口，手动选择粗扫或细扫。"""

    def __init__(self) -> None:
        super().__init__(title="单频测试 2", geometry=f"{dpix(1120)}x{dpix(760)}")
        self.root.configure(bg=COLOR_BG)
        self.root.option_add("*Font", (FONT_FAMILY, FONT_SIZE_BODY))
        self.pause_flag = threading.Event()
        self.closing = False
        self.fields: Dict[str, ttk.Entry] = {}
        self.labels: Dict[str, tk.StringVar] = {}
        self._build_controls()
        self._build_status()
        self._set_busy(False)
        self.root.update_idletasks()
        width = min(max(dpix(1100), self.root.winfo_reqwidth()), self.root.winfo_screenwidth() - 30)
        height = min(max(dpix(710), self.options.winfo_reqheight() + dpix(94)),
                     self.root.winfo_screenheight() - dpix(90))
        x = (self.root.winfo_screenwidth() - width) // 2
        y = (self.root.winfo_screenheight() - height) // 2 - dpix(25)
        self.root.geometry(f"{width}x{height}+{x}+{max(0, y)}")
        self.root.protocol("WM_DELETE_WINDOW", self._close)

    def _build_controls(self) -> None:
        left = ttk.Frame(self.root, padding=dpix(10))
        left.pack(side="left", fill="y")
        buttons = ttk.Frame(left)
        buttons.pack(side="bottom", fill="x", pady=(8, 0))
        self.coarse = tk.Button(buttons, text="粗扫", bg=COLOR_SUCCESS, fg=COLOR_WHITE,
                                command=lambda: self._start(False))
        self.fine = tk.Button(buttons, text="细扫", bg=COLOR_ACCENT, fg=COLOR_WHITE,
                              command=lambda: self._start(True))
        self.pause = tk.Button(buttons, text="暂停", bg=COLOR_WARNING, command=self._toggle_pause)
        self.stop = tk.Button(buttons, text="停止测试", bg=COLOR_LOG_ERROR, fg=COLOR_WHITE,
                              command=self._stop)
        for button in (self.coarse, self.fine, self.pause, self.stop):
            button.pack(side="left", fill="x", expand=True, padx=2, ipady=3)

        canvas = tk.Canvas(left, width=dpix(380), highlightthickness=0, bg=COLOR_BG)
        scroll = ttk.Scrollbar(left, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        canvas.pack(fill="both", expand=True)
        self.options = ttk.Frame(canvas)
        window = canvas.create_window(0, 0, window=self.options, anchor="nw")
        canvas.bind("<Configure>", lambda event: canvas.itemconfigure(window, width=event.width))
        self.options.bind("<Configure>", lambda event: canvas.configure(scrollregion=canvas.bbox("all")))

        def group(title: str) -> ttk.LabelFrame:
            """创建一个左侧参数分组。"""
            frame = ttk.LabelFrame(self.options, text=title, padding=(8, 4))
            frame.pack(fill="x", pady=(0, 6))
            frame.columnconfigure(1, weight=1)
            return frame

        def field(frame: ttk.LabelFrame, key: str, label: str, value: str = "") -> None:
            """在给定分组内添加一行参数。"""
            row = frame.grid_size()[1]
            ttk.Label(frame, text=label, width=21).grid(row=row, column=0, sticky="w", pady=2)
            if key == "port":
                entry = ttk.Combobox(frame, width=10)
            else:
                entry = ttk.Entry(frame, width=12)
            entry.insert(0, value)
            span = 1 if key in ("port", "output") else 2
            entry.grid(row=row, column=1, columnspan=span, sticky="ew", pady=2)
            self.fields[key] = entry

        connection = group("连接与地址")
        field(connection, "ip", "频谱仪 IP", CFG.network.single_freq_sa)
        field(connection, "port", "DFB 串口", CFG.serial.port_default)
        self.refresh = ttk.Button(connection, text="刷新", width=5, command=self._refresh_ports)
        self.refresh.grid(row=1, column=2, padx=(4, 0))
        self._refresh_ports()
        field(connection, "output", "输出目录", str(CFG.dirs.root / "SingleFrequency2"))
        self.browse = ttk.Button(connection, text="浏览", width=5,
                                 command=lambda: self.browse_dir(self.fields["output"]))
        self.browse.grid(row=2, column=2, padx=(4, 0))

        waves = group("波长设置（nm）")
        for index, name in enumerate(POINT_NAMES):
            field(waves, f"wave{index}", f"{name}波长")
        currents = group("电流设置（mA）")
        field(currents, "coarse", "粗扫电流")
        for i in range(1, 4):
            field(currents, f"fine{i}", f"细扫电流 {i}")
        stability = group("到位与保持")
        field(stability, "temp_tol", "温度容差（°C）", "0.05")
        field(stability, "current_tol", "电流容差（mA）", "1")
        field(stability, "temp_hold", "温度到位后保持（s）", "3")
        field(stability, "current_hold", "电流到位后保持（s）", "3")
        field(stability, "timeout", "到位超时（s）", "300")
        peaks = group("峰值检测")
        field(peaks, "guard", "邻域点数", "10")
        field(peaks, "threshold", "峰值阈值（dB）", "3")
        field(peaks, "prominence", "邻域显著性（dB）", "5")
        self.options.update_idletasks()
        canvas.configure(width=max(dpix(380), self.options.winfo_reqwidth()))

    def _build_status(self) -> None:
        right = ttk.Frame(self.root, padding=(0, 10, 10, 10))
        right.pack(fill="both", expand=True)
        panel = ttk.LabelFrame(right, text="扫描进度    0～18 GHz  ·  RBW 100 kHz", padding=12)
        panel.pack(fill="x")
        rows = [
            ("mode", "扫描模式", "stage", "当前步骤"),
            ("completed", "已完成段数", "hits", "出峰次数"),
            ("state", "状态", "remaining", "剩余保持"),
            ("target", "目标波长", "wave", "当前波长"),
            ("set_temp", "设置温度", "temp", "实际温度"),
            ("set_current", "设置电流", "current", "实际电流"),
        ]
        for row, (key1, title1, key2, title2) in enumerate(rows):
            for column, key, title in ((0, key1, title1), (2, key2, title2)):
                ttk.Label(panel, text=title).grid(row=row, column=column, sticky="w", pady=5)
                self.labels[key] = tk.StringVar(value="—")
                ttk.Label(panel, textvariable=self.labels[key], foreground=COLOR_ACCENT,
                          font=(FONT_FAMILY, FONT_SIZE_BODY, "bold")).grid(
                              row=row, column=column + 1, sticky="w", padx=(8, 12))
        panel.columnconfigure(1, weight=1)
        panel.columnconfigure(3, weight=1)
        self.progress = ttk.Progressbar(panel, mode="determinate")
        self.progress.grid(row=len(rows), column=0, columnspan=4, sticky="ew", pady=(8, 0))
        self.labels["state"].set("就绪")
        logs = ttk.LabelFrame(right, text="运行日志", padding=6)
        logs.pack(fill="both", expand=True, pady=(10, 0))
        self.log_box = ScrolledText(logs, width=56, height=12, wrap="word", relief="flat",
                                    font=(FONT_FAMILY, FONT_SIZE_BODY), padx=6, pady=6)
        self.log_box.pack(fill="both", expand=True)

    def _refresh_ports(self) -> None:
        try:
            self.fields["port"]["values"] = [port.device for port in list_ports.comports()]
        except OSError as exc:
            messagebox.showerror("串口刷新失败", str(exc), parent=self.root)

    def _settings(self, fine: bool) -> ScanSettings:
        values = {key: widget.get().strip() for key, widget in self.fields.items()}
        for key, label in (("ip", "频谱仪 IP"), ("port", "DFB 串口"), ("output", "输出目录")):
            if not values[key]:
                raise ValueError(f"请填写{label}")

        def number(key: str, title: str, positive: bool = False) -> float:
            """解析输入，拒绝非有限数和超出范围的值。"""
            try:
                value = float(values[key])
            except ValueError as exc:
                raise ValueError(f"请填写有效的{title}") from exc
            if not math.isfinite(value) or value < 0 or (positive and value == 0):
                raise ValueError(f"{title}应为{'正数' if positive else '非负数'}")
            return value

        waves = [number(f"wave{i}", f"{name}波长", True) for i, name in enumerate(POINT_NAMES)]
        if any(round(w, 4) != w for w in waves):
            raise ValueError("波长最多保留 4 位小数")
        currents = []
        for key in (("fine1", "fine2", "fine3") if fine else ("coarse",)):
            current = number(key, f"细扫电流 {key[-1]}" if fine else "粗扫电流", True)
            if not current.is_integer() or current > 65535:
                raise ValueError("电流应为 1～65535 的整数（mA）")
            currents.append(int(current))
        if len(set(currents)) != len(currents):
            raise ValueError("请填写三个不同的细扫电流")
        guard = number("guard", "邻域点数", True)
        if not guard.is_integer():
            raise ValueError("邻域点数必须为正整数")
        return ScanSettings(
            ip=values["ip"], port=values["port"], output=os.path.abspath(values["output"]),
            wavelengths=(waves[0], waves[1], waves[2]), currents=tuple(currents),
            temp_tol=number("temp_tol", "温度容差"), current_tol=number("current_tol", "电流容差"),
            temp_hold=number("temp_hold", "温度保持时间"), current_hold=number("current_hold", "电流保持时间"),
            timeout=number("timeout", "到位超时时间", True), guard=int(guard),
            threshold=number("threshold", "峰值阈值"), prominence=number("prominence", "邻域显著性"),
        )

    def _set_busy(self, busy: bool) -> None:
        for widget in (*self.fields.values(), self.refresh, self.browse, self.coarse, self.fine):
            widget.configure(state="disabled" if busy else "normal")
        self.pause.configure(text="暂停", state="normal" if busy else "disabled")
        self.stop.configure(state="normal" if busy else "disabled")

    def _update(self, **values: object) -> None:
        def display() -> None:
            """在 Tk 主线程同步状态和进度。"""
            for key, value in values.items():
                if key == "progress":
                    self.progress.configure(value=value)
                else:
                    self.labels[key].set(str(value))

        self.root.after(0, display)

    def _start(self, fine: bool) -> None:
        if self.worker and self.worker.is_alive():
            return
        try:
            settings = self._settings(fine)
        except ValueError as exc:
            messagebox.showerror("参数错误", str(exc), parent=self.root)
            return
        self.pause_flag.clear()
        self._set_busy(True)
        runner = ScanRunner(settings, self.stop_flag, self.pause_flag, self.log, self._update)
        for label in self.labels.values():
            label.set("—")
        self.labels["mode"].set(settings.mode)
        self.labels["completed"].set(f"0/{len(runner.steps)}")
        self.labels["hits"].set("0")
        self.progress.configure(maximum=len(runner.steps), value=0)
        self.log(f"开始{settings.mode}，共 {len(runner.steps)} 段")
        self.start_worker(lambda: self._execute(runner))
        self.root.after(100, self._watch_worker)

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

    def _watch_worker(self) -> None:
        if self.worker and self.worker.is_alive():
            self.root.after(100, self._watch_worker)
        elif self.closing:
            self.root.destroy()
        else:
            self._set_busy(False)

    def _toggle_pause(self) -> None:
        if self.pause_flag.is_set():
            self.pause_flag.clear()
            self.pause.configure(text="暂停")
            self.log("继续测试")
        else:
            self.pause_flag.set()
            self.pause.configure(text="继续")
            self.log("已暂停，保留当前迹线")

    def _stop(self) -> None:
        self.stop_flag.set()
        self.pause.configure(state="disabled")
        self.stop.configure(state="disabled")
        self.log("正在停止，等待设备释放…")

    def _close(self) -> None:
        if self.worker and self.worker.is_alive():
            self.closing = True
            self._stop()
        else:
            self.root.destroy()


if __name__ == "__main__":
    SingleFrequency2GUI().run()
