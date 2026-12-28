"""离线验证单频2的电流通道选择、扫描与中断恢复，不打开串口或频谱仪。"""

from __future__ import annotations

import struct
import sys
import tempfile
import threading
import tkinter as tk
import unittest
from dataclasses import replace
from pathlib import Path
from typing import List, Optional, Tuple
from unittest.mock import Mock, patch

import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from path_a import SingleFrequency2 as sf


class ChannelTest(unittest.TestCase):
    """模拟双管 DFB 的查询响应，使用真实解析、设置和扫描流程。"""

    def setUp(self) -> None:
        """为两路设置不同的量程、初始设定值和实测值。"""
        output = tempfile.TemporaryDirectory()
        self.addCleanup(output.cleanup)
        self.settings = sf.ScanSettings("offline", "offline", output.name, (1064, 1065, 1063),
                                        (301,), temp_hold=0, current_hold=0, timeout=1)
        self.seed, self.actual, self.amp_set, self.amp, self.temp = 173, 171, 520, 521, 28600
        self.limits = (600, 100, 900, 300)
        self.writes: List[Tuple[int, int]] = []
        self.analyzer = Mock()
        self.analyzer.finish_segment.return_value = (np.arange(51), np.full(51, -100.0))
        self.laser = sf.ScanLaser("offline", log_func=Mock())
        self.laser.serial = Mock(is_open=True)
        self.enterContext(patch.object(sf.DFBLaserController, "_send_frame", side_effect=self._frame))
        self.enterContext(patch.object(sf, "POLL_S", 0))

    def _frame(self, cmd: int, payload: bytes, timeout: Optional[float]) -> Optional[bytes]:
        """模拟串口层的已校验帧，电流2的两个字节中间填入二极管温度。"""
        if cmd == 0xA9:
            data = bytearray(40)
            struct.pack_into(">HHH", data, 2, self.temp, self.seed, self.amp_set)
            data[14], data[17] = divmod(self.amp, 256)
            struct.pack_into(">H", data, 15, 25123)
            struct.pack_into(">H", data, 18, self.temp)
            struct.pack_into(">H", data, 23, self.actual)
            return bytes([0x50, 0, self.laser.addr, 0xB7, 40]) + data + b"\0\0\r\n"
        if cmd == 0xAA:
            data = bytearray(124)
            struct.pack_into(">hi", data, 25, 10000, 10610000)
            struct.pack_into(">HHx4H", data, 95, 57000, 0, *self.limits)
            return bytes([0x50, 0, self.laser.addr, 0xB0, 124]) + data + b"\0\0\r\n"
        value, save = struct.unpack(">HB", payload)
        self.assertEqual(save, 0)
        if cmd == 0xA5:
            self.temp = value
        else:
            self.writes.append((cmd, value))
            if cmd == 0xA3:
                self.seed = self.actual = value
            elif cmd == 0xA4:
                self.amp_set = self.amp = value
            else:
                self.fail(f"意外指令 {cmd:#x}")
        return None

    def _runner(self, settings: sf.ScanSettings) -> sf.ScanRunner:
        """注入已连接的模拟设备，覆盖手动连接后再选通道的情形。"""
        return sf.ScanRunner(settings, threading.Event(), threading.Event(), Mock(), Mock(),
                             laser=self.laser, analyzer=self.analyzer)

    def test_scan(self) -> None:
        """两路分别跑完粗扫和细扫，检查首电流、切换顺序、最终读数及另一通道不变。"""
        self.assertIs(self.settings.channel, sf.CurrentChannel.SEED)
        for channel, cmd in ((sf.CurrentChannel.SEED, 0xA3), (sf.CurrentChannel.AMPLIFIER, 0xA4)):
            for currents in ((301,), (301, 402, 503)):
                with self.subTest(channel=channel, currents=currents):
                    self.writes.clear()
                    self.seed, self.actual, self.amp_set, self.amp = 173, 171, 520, 521
                    runner = self._runner(replace(self.settings, channel=channel, currents=currents))
                    runner.run()
                    expected = (301,) if len(currents) == 1 else (301, 402, 503, 301)
                    self.assertEqual(self.writes, [(cmd, value) for value in expected])
                    self.assertEqual((self.seed, self.amp), (301, 521) if cmd == 0xA3 else (173, 301))
                    reads = [call.kwargs for call in runner.update.call_args_list if "current" in call.kwargs]
                    self.assertEqual(reads[-1]["current"], "301 mA")
                    self.assertEqual(reads[-1]["set_current"], "301 mA")

    def test_channel_limits(self) -> None:
        """检查两路不同量程的边界，并在细扫末点越界时阻止整轮写入。"""
        for channel, low, high in ((sf.CurrentChannel.SEED, 100, 600),
                                   (sf.CurrentChannel.AMPLIFIER, 300, 900)):
            cfg = replace(self.settings, channel=channel, currents=(low, 401, high))
            self.assertEqual(self.laser.targets(cfg), (30000, 40000, 20000))
            for bad in (low - 1, high + 1):
                with self.subTest(channel=channel, bad=bad):
                    runner = self._runner(replace(cfg, currents=(301, 402, bad)))
                    with self.assertRaisesRegex(ValueError, f"{channel.value} {bad} mA 超出范围"):
                        runner.run()
        self.assertEqual(self.writes, [])
        self.analyzer.configure.assert_not_called()

    def test_disabled_amplifier(self) -> None:
        """复现设备限值 02 58 00 64 00 00 00 00，不允许回退到种子量程。"""
        self.limits = struct.unpack(">4H", bytes.fromhex("02 58 00 64 00 00 00 00"))
        cfg = replace(self.settings, channel=sf.CurrentChannel.AMPLIFIER)
        with patch.object(self.laser, "write_temperature") as temperature:
            with self.assertRaisesRegex(ValueError, "放大器电流上下限均为 0"):
                self._runner(cfg).run()
            temperature.assert_not_called()
        self.assertEqual(self.writes, [])
        self.analyzer.configure.assert_not_called()
        self._runner(self.settings).run()
        self.assertEqual(self.writes, [(0xA3, 301)])

    def test_stop(self) -> None:
        """停止时两路均恢复各自的原设定值，并还原光栅温度。"""
        for channel, cmd, original in ((sf.CurrentChannel.SEED, 0xA3, 173),
                                       (sf.CurrentChannel.AMPLIFIER, 0xA4, 520)):
            with self.subTest(channel=channel):
                self.writes.clear()
                runner = self._runner(replace(self.settings, channel=channel))
                self.analyzer.begin_segment.side_effect = runner.stop.set
                with self.assertRaises(sf.ScanStopped):
                    runner.run()
                self.assertEqual(self.writes, [(cmd, 301), (cmd, original)])
                self.assertEqual(self.temp, 28600)

    def test_hold_only_checks_changed_quantity(self) -> None:
        """另一实测量一直越界也能保持，只有本段调节量越界才重新累计三次。"""
        for channel in sf.CurrentChannel:
            for change_current in (False, True):
                with self.subTest(channel=channel, change_current=change_current):
                    cfg = replace(self.settings, channel=channel, currents=(600,), current_tol=3,
                                  temp_hold=2, current_hold=2, timeout=15)
                    runner = self._runner(cfg)
                    runner.temperatures = (50547,)
                    step = sf.Step(600, 0, "变流" if change_current else "变温", change_current)
                    runner.stage = step.direction
                    good = {"grating_set_temp": 50.547, channel.setting_key: 600,
                            "grating_temp": 50.608 if change_current else 50.515,
                            channel.readback_key: 602 if change_current else 604}
                    bad = dict(good, grating_temp=50.608, **{channel.readback_key: 604})
                    # 第 3 秒开始保持，第 4 秒越界，第 7 秒重新计时，第 9 秒完成。
                    samples = [good] * 3 + [bad] + [good] * 5
                    times = [0] + [t for t in range(1, 10) for _ in range(2)]
                    with patch.object(runner, "_read", side_effect=samples) as read, \
                            patch.object(runner, "_checkpoint", side_effect=times):
                        self.assertEqual(runner._wait_for_target(step), good)
                    self.assertEqual(read.call_count, 9)
                    logs = [call.args[0] for call in runner.log.call_args_list]
                    self.assertEqual(sum("连续 3 次到位" in line for line in logs), 2)
                    warning, = [line for line in logs if "保持期间超出容差" in line]
                    self.assertIn("已保持 1.0/2 s", warning)
                    if change_current:
                        self.assertIn(f"{channel.value}回读 604 mA", warning)
                        self.assertIn("597～603 mA", warning)
                        self.assertNotIn("光栅温度", warning)
                    else:
                        self.assertIn("光栅温度回读 50.608 °C", warning)
                        self.assertIn("50.497～50.597 °C", warning)
                        self.assertNotIn("电流", warning)

    def test_amplifier_setting_mismatch(self) -> None:
        """实测已到位但设备设定偏差 1 mA 时，仍须中断并恢复原设定。"""
        runner = self._runner(replace(self.settings, channel=sf.CurrentChannel.AMPLIFIER))
        self.analyzer.begin_segment.side_effect = lambda: setattr(self, "amp_set", 302)
        with self.assertRaisesRegex(OSError, "放大器电流设置回读不符，期望 301 mA，回读 302 mA"):
            runner.run()
        self.assertEqual(self.writes, [(0xA4, 301), (0xA4, 520)])
        reads = [call.kwargs for call in runner.update.call_args_list if "current" in call.kwargs]
        self.assertEqual(reads[-2]["set_current"], "302 mA")
        self.assertEqual(reads[-2]["current"], "301 mA")
        self.analyzer.finish_segment.assert_not_called()

    def test_amplifier_peak(self) -> None:
        """目标301，回读300，按1 mA容差到位，文件记录放大器读数。"""
        runner = self._runner(replace(self.settings, channel=sf.CurrentChannel.AMPLIFIER))
        x = np.linspace(0, 18e9, 51)
        y = np.full(51, -100.0)
        y[25] = -60
        flat = self.analyzer.finish_segment.return_value
        self.analyzer.finish_segment.side_effect = [(x, y), flat, flat]
        self.analyzer.begin_segment.side_effect = lambda: setattr(self, "amp", 300)
        runner.run()
        self.assertEqual(runner.hits, 1)
        files = list(Path(runner.output).iterdir())
        self.assertEqual(len(files), 3)
        self.assertTrue(all("_AMP_I300mA_" in path.name for path in files))
        reads = [call.kwargs for call in runner.update.call_args_list if "current" in call.kwargs]
        self.assertEqual(reads[-1]["current"], "300 mA")
        self.assertEqual(reads[-1]["set_current"], "301 mA")

    def test_amplifier_timeout(self) -> None:
        """即使种子电流恰好到位，放大器未到位也必须超时并恢复。"""
        self.seed = self.actual = 301
        runner = self._runner(replace(self.settings, channel=sf.CurrentChannel.AMPLIFIER, timeout=0.1))
        read = self.laser.read_status

        def stuck() -> sf.Status:
            """模拟放大器一直未到位。"""
            return dict(read(), current2=521)

        with patch.object(self.laser, "read_status", side_effect=stuck), patch.object(sf, "POLL_S", 0.02):
            with self.assertRaisesRegex(TimeoutError, "放大器电流回读 521"):
                runner.run()
        self.assertEqual(self.writes, [(0xA4, 301), (0xA4, 520)])
        self.analyzer.begin_segment.assert_not_called()

    def test_gui(self) -> None:
        """检查默认项、切换、读数清空及扫描锁定，不枚举本机串口。"""
        root = tk.Tk()
        root.withdraw()
        self.addCleanup(root.destroy)
        with patch.object(sf.list_ports, "comports", return_value=[]):
            gui = sf.SingleFrequency2GUI(root)
        for key, value in dict(port="offline", ip="offline", wave0="1064", wave1="1065", wave2="1063",
                               coarse="301", fine1="301", fine2="402", fine3="503").items():
            gui.fields[key].delete(0, "end")
            gui.fields[key].insert(0, value)
        seed, amp = gui.channel_buttons
        self.assertTrue(seed.instate(["selected"]))
        self.assertIs(gui._settings(False).channel, sf.CurrentChannel.SEED)
        gui.labels["current"].set("171 mA")
        amp.invoke()
        self.assertEqual(gui.labels["current"].get(), "—")
        self.assertEqual(gui.current_title.cget("text"), "放大器电流实测")
        self.assertEqual(gui.current_caption.cget("text"), "设置")
        for fine in (True, False):
            self.assertIs(gui._settings(fine).channel, sf.CurrentChannel.AMPLIFIER)
        gui._set_busy(True)
        seed.invoke()
        self.assertTrue(amp.instate(["selected", "disabled"]))
        gui._set_busy(False)
        seed.invoke()
        self.assertEqual(gui.current_title.cget("text"), "种子电流实测")
        self.assertEqual(gui.current_caption.cget("text"), "设置")
        self.assertIs(gui._settings(True).channel, sf.CurrentChannel.SEED)


if __name__ == "__main__":
    unittest.main()
