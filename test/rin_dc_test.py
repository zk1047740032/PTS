"""RIN 自动与手动 DC 离线测试。使用临时配置、模拟 VISA，禁止接触现场数据。"""
from __future__ import annotations

import sys
import tempfile
import threading
import tkinter as tk
from pathlib import Path
from queue import Queue
from typing import List
from unittest.mock import MagicMock, Mock, call, patch
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import main_platform
from core.config import Config
from path_a import Rin_FSV3004 as rin
from report import data_collector
from report.template_generator import generate_report
from utils import config_params_panel as config


def check_config(root: tk.Tk) -> None:
    """验证旧配置、保存默认值和重新加载，不改变时域设置。"""
    config.save_user_overrides({"rin.dc_initial": "2.30", "time_domain.scope_channel": "CHAN2"})
    config.apply_user_overrides_to_cfg()
    assert config.CFG.network.rin_scope == "192.168.7.17"
    assert config.CFG.rin.dc_mode == "手动输入"
    dialog = tk.Toplevel(root)
    dialog.withdraw()
    panel = config.ConfigParamsPanel(dialog)
    panel._notebook.select(panel._tab_frames["RIN"])
    panel._on_tab_changed(tk.Event())
    panel._entry_vars["rin.dc_mode"].set("自动读取")
    panel._entry_vars["network.rin_scope"].set("192.168.7.88")
    panel._save()
    dialog.destroy()
    saved = config.load_user_overrides()
    assert saved["rin.dc_mode"] == "自动读取" and saved["network.rin_scope"] == "192.168.7.88"
    assert saved["time_domain.scope_channel"] == "CHAN2" and saved["rin.dc_initial"] == "2.30"
    with patch.object(config, "CFG", Config()):
        config.apply_user_overrides_to_cfg()
        assert config.CFG.rin.dc_mode == "自动读取"
        assert config.CFG.network.rin_scope == "192.168.7.88"
        assert config.CFG.network.scope == "192.168.7.12"


def check_reading(scope: MagicMock) -> None:
    """检查读数格式、无效值、错误设备、停止和资源释放。"""
    stop = Mock(spec=threading.Event)
    stop.is_set.return_value = stop.wait.return_value = False
    scope.idn = "RIGOL TECHNOLOGIES,DS1104Z Plus,TEST,1.0"
    for raw in ("9.91E+37", "9.900000e+37", "NaN", "inf", "0", "-2", "", "error"):
        scope.query.side_effect = ["DC", raw]
        try:
            rin.read_rin_dc("192.168.7.17", stop, Mock())
        except ValueError:
            pass
        else:
            raise AssertionError(raw)
    assert scope.close.call_count == 8
    scope.reset_mock()
    scope.idn = "Other,FSV3004"
    try:
        rin.read_rin_dc("192.168.7.17", stop, Mock())
    except ValueError:
        pass
    else:
        raise AssertionError("不应向其他设备发送配置指令")
    scope.write.assert_not_called()
    scope.close.assert_called_once()
    scope.idn = "RIGOL TECHNOLOGIES,DS1104Z,TEST,1.0"
    stop.wait.return_value = True
    try:
        rin.read_rin_dc("192.168.7.17", stop, Mock())
    except InterruptedError:
        pass
    else:
        raise AssertionError("等待期间停止后不应继续读数")
    scope.query.assert_not_called()
    scope.reset_mock()


def run_once(gui: rin.RinGUI) -> None:
    """运行真实 Tk 事件循环，等待后台线程结束并核对控件恢复。"""
    gui.start_rin()
    assert all(item["state"] == "disabled" for item in gui.dc_checks)

    def poll() -> None:
        if gui.running_task is None:
            gui.root.quit()
        else:
            gui.root.after(10, poll)

    timeout = gui.root.after(5000, gui.root.quit)
    gui.root.after(10, poll)
    gui.root.mainloop()
    gui.root.after_cancel(timeout)
    assert gui.running_task is None
    assert all(item["state"] == "normal" for item in gui.dc_checks)


def check_panel(root: tk.Tk, scope: MagicMock, folder: Path) -> None:
    """同一频谱分别使用自动和手动 DC，核对计算、报错和历史数据保护。"""
    gui = rin.RinGUI(root)
    auto, manual = gui.dc_checks
    dc, ip = gui.entries["dc_value"], gui.entries["scope_ip"]
    assert dc["state"] == "disabled" and ip["state"] == "normal"
    assert ip.get() == "192.168.7.88"
    auto.invoke()
    assert gui.dc_mode.get() == "自动读取"
    gui.manual_dc.set("2.51")
    data = folder / "test.DAT"
    data.write_text("".join(f"{i},0.000002\n" for i in range(1, 2002)), encoding="utf-8")
    curves: List[List[float]] = []

    def process(test: rin.RinTest) -> None:
        assert test.dc_value == 1.15 and scope.close.called
        test.file_paths = [str(data)]
        test.process_files()
        curves.append(test.ddy)

    scope.query.side_effect = ["DC\n", "2.300000E+00\n"]
    with patch.object(rin.RinTest, "run", process):
        run_once(gui)
        assert float(dc.get()) == 2.30 and dc["state"] == "disabled"
        scope.connect.assert_called_once_with("TCPIP::192.168.7.88::inst0::INSTR", idn=True)
        assert scope.write.call_args_list == [call(":CHAN1:DISP ON"), call(":CHAN1:COUP DC"), call(":RUN")]
        assert scope.query.call_args_list == [call(":CHAN1:COUP?"), call(":MEAS:ITEM? VAVG,CHAN1")]
        manual.invoke()
        manual.invoke()
        assert ip["state"] == "disabled" and dc["state"] == "normal" and dc.get() == "2.51"
        gui.manual_dc.set("2.30")
        with patch.object(rin, "VisaInstrument", side_effect=AssertionError("手动模式访问了示波器")):
            run_once(gui)
        assert len(curves) == 2 and len(curves[0]) == 2001 and curves[0] == curves[1]
        assert config.load_user_overrides()["rin.dc_mode"] == "自动读取"

    auto.invoke()
    image = folder / "Rin.png"
    image.write_bytes(b"old")
    (folder / "rin_figure2_max.csv").write_text("0.123", encoding="utf-8")
    assert data_collector.assemble_report_data()["text_rin"] == 0.123
    scope.connect.return_value = False
    with patch.object(rin.RinTest, "run") as run, patch.object(rin.messagebox, "showerror") as popup:
        run_once(gui)
        run.assert_not_called()
        popup.assert_called_once()
        assert not dc.get() and image.read_bytes() == b"old"
        report = data_collector.assemble_report_data()
        assert not report["img_rin"] and report["text_rin"].startswith("(未读取")
        template = Path(__file__).resolve().parents[1] / "report" / "templates" / "template_default.docx"
        output = folder / "test.docx"
        generate_report(str(template), str(output), {k: report[k] for k in ("img_rin", "text_rin")})
        with ZipFile(output) as doc:
            xml = doc.read("word/document.xml").decode("utf-8")
            assert report["text_rin"] in xml and "【暂无】" in xml and ">0.123<" not in xml

    def clear_test_data(directory: str, log_func: Mock) -> None:
        """仅允许清理测试临时目录。"""
        assert Path(directory) == folder
        clear_directory(directory, log_func=log_func)

    clear_directory = rin.clear_directory
    with patch.object(rin, "clear_directory", clear_test_data):
        rin.RinTest(log_func=Mock()).prepare()
    assert not rin.RIN_DC_FAILED.exists()


def check_one_click() -> None:
    """模拟平台向预开窗口发 START，确认失败上报、无阻塞弹框并退出。"""
    messages, commands = Queue(), Queue()
    commands.put("START")
    window = rin.RinGUI()
    window.root.withdraw()
    timeout = Mock(side_effect=window.root.quit)
    window.root.after(6000, timeout)
    platform = Mock()
    platform.processes = {}

    def start_module(name: str, auto_start: bool) -> None:
        """同步执行模拟 RIN 子进程，其余模块仅记录启动顺序。"""
        if name == "Rin_FSV3004" and auto_start:
            main_platform.run_module_process(name, "start_rin", messages, commands)

    platform.start_module_process.side_effect = start_module
    groups = {"ch3": ["Rin_FSV3004", "种子光(一键测试)"], "ch4": ["底噪(一键测试)"]}
    with (patch.object(rin, "RinGUI", return_value=window),
          patch.object(rin.messagebox, "showerror") as popup,
          patch.object(main_platform, "time"),
          patch.object(rin.RinTest, "run") as run):
        main_platform.IntegratedPlatform._orchestrate_channel_tests(platform, groups)
        timeout.assert_not_called()
        popup.assert_not_called()
        run.assert_not_called()
    assert platform.start_module_process.call_args_list == [
        call(name, auto_start=True) for name in groups["ch3"] + groups["ch4"]]
    events = list(messages.queue)
    assert any(kind == "error" and "自动读取 DC 失败" in msg for _, kind, msg in events)
    assert events[-1][1] == "completed" and window._one_click_test


def main() -> None:
    """所有文件写入均限定在本次创建的临时目录。"""
    cfg = Config()
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp) / "results"
        folder.mkdir()
        marker = folder / ".rin_dc_failed"
        object.__setattr__(cfg.dirs, "rin_fsv3004", folder)
        with (patch.object(config, "_USER_CONFIG_PATH", Path(tmp) / "config.json"),
              patch.object(config, "CFG", cfg), patch.object(rin, "CFG", cfg),
              patch.object(rin, "RIN_DC_FAILED", marker), patch.object(rin, "RIN_REPORT_DIR", folder),
              patch.object(data_collector, "RIN_DC_FAILED", marker),
              patch.object(data_collector, "RIN_REPORT_DIR", folder),
              patch.object(rin, "VisaInstrument") as visa,
              patch("core.base_instrument.pyvisa.ResourceManager", side_effect=AssertionError("禁止实机连接"))):
            root = tk.Tk()
            root.withdraw()
            try:
                check_config(root)
                check_reading(visa.return_value)
                check_panel(root, visa.return_value, folder)
            finally:
                root.destroy()
            check_one_click()
    print("RIN DC 离线测试通过")


if __name__ == "__main__":
    main()
