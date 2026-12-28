"""模拟 4052 的 VISA 会话，离线验证单频2的指令、错误定位和超时收尾。"""

from __future__ import annotations

import sys
import tempfile
import threading
import unittest
from pathlib import Path
from typing import Dict, List
from unittest.mock import Mock, patch

from pyvisa.constants import StatusCode
from pyvisa.errors import VisaIOError

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from path_a import SingleFrequency2 as sf


class AnalyzerTest(unittest.TestCase):
    """在 VISA 层模拟命令顺序及 4052 的逐条出队行为。"""

    def setUp(self) -> None:
        """为每个用例创建独立会话，不打开真实网口。"""
        self.commands: List[str] = []
        self.logs: List[str] = []
        self.errors: List[str] = []
        self.inject: Dict[str, List[str]] = {}
        self.timeout = ""
        self.replies = {
            "*IDN?": "Ceyear,4052D,offline,1",
            "*OPC?": "+1",
            ":SENSe:FREQuency:STARt?": "0",
            ":SENSe:FREQuency:STOP?": "1.8E10",
            ":SENSe:BANDwidth:RESolution?": "100000",
            ":INITiate:CONTinuous?": "1",
            ":SWEep:POINts?": "3",
            ":TRACe:DATA? TRACE1": "-100,-90,-101",
        }
        self.device = Mock()
        self.device.query.side_effect = self._exchange
        self.device.write.side_effect = self._exchange
        manager = self.enterContext(patch("core.base_instrument.pyvisa.ResourceManager"))
        manager.return_value.open_resource.return_value = self.device
        self.analyzer = sf.FullSpanAnalyzer("offline", log=self.logs.append)
        self.addCleanup(self.analyzer.close)
        self.assertTrue(self.analyzer.connect())
        self.assertEqual(self.commands, ["*IDN?"])

    def _exchange(self, command: str) -> str:
        """记录原指令，按用例注入状态、错误队列或通信异常。"""
        self.commands.append(command)
        if command == self.timeout:
            raise VisaIOError(StatusCode.error_timeout)
        if command == ":SYST:ERR?":
            return self.errors.pop(0) if self.errors else '+0,"No error"'
        self.errors.extend(self.inject.get(command, []))
        if command.startswith(":TRAC1:TYPE "):
            self.replies[":TRAC1:TYPE?"] = command.split()[1].upper()[:4]
        return self.replies[command] if "?" in command else ""

    def test_segments(self) -> None:
        """检查每段刷新、最大保持、回读及每条指令后的独立查错。"""
        self.errors.append('-113,"prior error"')
        self.analyzer.configure()
        self.assertTrue(any("扫描前已有错误" in line and "prior error" in line for line in self.logs))
        for _ in range(2):
            start = len(self.commands)
            self.analyzer.begin_segment()
            x, y = self.analyzer.finish_segment(1)
            self.assertEqual(x.tolist(), [0, 9e9, 18e9])
            self.assertEqual(y.tolist(), [-100, -90, -101])
            self.assertEqual(self.commands[start::2], [
                ":TRAC1:TYPE WRITe", ":TRAC1:TYPE MAXHold", "*OPC?", ":INITiate:CONTinuous ON",
                ":INITiate:CONTinuous?", ":TRAC1:TYPE?", ":INITiate:CONTinuous OFF", "*OPC?",
                ":SWEep:POINts?", ":TRACe:DATA? TRACE1",
            ])
        self.analyzer.end_scan()
        self.assertEqual(self.commands[1:3], [":SYST:ERR?"] * 2)
        self.assertTrue(all(cmd == ":SYST:ERR?" for cmd in self.commands[4::2]))
        self.assertIn(":FORMat:TRACe:DATA ASCii", self.commands)
        self.assertEqual(self.commands[-4::2], [":INITiate:CONTinuous OFF", ":TRAC1:TYPE WRITe"])
        for old in (":ABOR", ":TRACe:CLE", ":TRACe:MODE", ":AVERage:STAT", ":CALC:MARK"):
            self.assertFalse(any(cmd.startswith(old) for cmd in self.commands))

    def test_write_errors(self) -> None:
        """同一条指令的多条错误保留原文，避免串到下一条指令。"""
        cmd = ":TRAC1:TYPE MAXHold"
        self.analyzer.configure()
        self.inject[cmd] = ['-113,"未定义命令"'.encode("gbk").decode("latin-1"), '-108,"Bad parameter"']
        with self.assertRaisesRegex(OSError, cmd):
            self.analyzer.begin_segment()
        for detail in ('-113,"未定义命令"', '-108,"Bad parameter"'):
            self.assertTrue(any(cmd in line and detail in line for line in self.logs))
        self.assertNotIn(":INITiate:CONTinuous ON", self.commands)
        self.analyzer.end_scan()
        self.assertFalse(self.errors)

    def test_query_error(self) -> None:
        """轨迹响应即便可以解析，也不得忽略仪器返回的错误。"""
        cmd = ":TRACe:DATA? TRACE1"
        self.inject[cmd] = ['-200,"Execution error"']
        with self.assertRaises(OSError):
            self.analyzer.finish_segment(1)
        self.assertTrue(any(cmd in line and "-200" in line for line in self.logs))

    def test_error_query_timeout(self) -> None:
        """查错本身超时时，同时列出查询命令和正在检查的指令。"""
        self.analyzer.configure()
        self.timeout = ":SYST:ERR?"
        with self.assertRaises(OSError):
            self.analyzer.begin_segment()
        self.assertTrue(any(":SYST:ERR?" in line and ":TRAC1:TYPE WRITe" in line
                            and "VI_ERROR_TMO" in line for line in self.logs))

    def test_bad_queue(self) -> None:
        """错误响应异常或持续报错时有界退出，且不开始配置。"""
        self.errors.append("invalid")
        with self.assertRaisesRegex(OSError, "格式异常"):
            self.analyzer.configure()
        self.assertTrue(self.analyzer.connect())
        self.errors.extend(['-100,"Command error"'] * 40)
        with self.assertRaisesRegex(OSError, "停止查询"):
            self.analyzer.configure()
        self.assertNotIn(":INITiate:CONTinuous OFF", self.commands)

    def _run_failure(self, expected: str) -> None:
        """执行到首段失败，核实原始异常、DFB 设定恢复和连接释放。"""
        laser = Mock()
        laser.targets.return_value = (30000, 40000, 20000)
        original = dict(set_current=172, actual_current=172, grating_set_temp=28,
                        grating_temp=28, wavelength=1064)
        center = dict(original, set_current=300, actual_current=300, grating_set_temp=30, grating_temp=30)
        high = dict(center, grating_set_temp=40, grating_temp=40)
        laser.read_status.side_effect = [original] + [center] * 3 + [high] * 3 + [original]
        with tempfile.TemporaryDirectory() as output, patch.object(sf, "POLL_S", 0):
            settings = sf.ScanSettings("offline", "offline", output, (1064, 1065, 1063), (300,), temp_hold=0)
            runner = sf.ScanRunner(settings, threading.Event(), threading.Event(), self.logs.append,
                                   Mock(), laser=laser, analyzer=self.analyzer)
            with self.assertRaisesRegex(OSError, expected):
                runner.run()
        laser.write_current.assert_called_with(172, sf.CurrentChannel.SEED)
        laser.write_temperature.assert_called_with(28000)
        laser.close.assert_called_once()
        self.device.close.assert_called_once()

    def test_trace_timeout_restores_laser(self) -> None:
        """读取迹线超时后不重复等待，仍恢复原 DFB 设定并关闭两台设备。"""
        self.timeout = ":TRACe:DATA? TRACE1"
        self._run_failure("VI_ERROR_TMO")
        self.assertEqual(self.commands[-1], self.timeout)
        self.assertTrue(any(self.timeout in line and "VI_ERROR_TMO" in line for line in self.logs))

    def test_cleanup_error_preserves_first_failure(self) -> None:
        """清理阶段另有错误时分别定位，保留原始失败并恢复设备。"""
        trigger = ":TRACe:DATA? TRACE1"
        cleanup = ":TRAC1:TYPE WRITe"

        def exchange(command: str) -> str:
            """仅在读迹线之后注入收尾指令错误。"""
            if command == trigger:
                self.inject[trigger] = ['-200,"Execution error"']
                self.inject[cleanup] = ['-113,"Undefined header"']
            return self._exchange(command)

        self.device.query.side_effect = exchange
        self._run_failure("TRACe:DATA")
        self.assertTrue(any(trigger in line and "-200" in line for line in self.logs))
        self.assertTrue(any(cleanup in line and "-113" in line for line in self.logs))


if __name__ == "__main__":
    unittest.main()
