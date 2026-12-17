"""离线核对 RIN 结果弹窗、日志和 CSV，不连接仪器。"""

from __future__ import annotations

import csv
import sys
import tempfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from path_a import Rin_FSV3004 as rin


def main() -> None:
    """用模拟曲线检查手动和一键测试的输出、无效点及写入失败处理。"""
    rin.plt.switch_backend("Agg")
    logs = []
    runner = rin.RinTest(log_func=logs.append)
    runner.ddx = [1000, 10000, 100000, 114400, 200000, 1000000]
    runner.ddy = [-128.3601, -145.751, -148.223, -146.090, -149, -147.044]
    runner.RIN_power = runner.compute_rin_power(runner.ddx, runner.ddy)

    with (
        tempfile.TemporaryDirectory() as output,
        patch.object(rin.tk, "Toplevel"),
        patch.object(rin.tk, "Frame"),
        patch.object(rin.tk, "Button"),
        patch.object(rin, "FigureCanvasTkAgg"),
        patch.object(rin.messagebox, "showinfo") as popup,
    ):
        runner.save_path = output
        path = Path(output) / "rin_result.csv"
        runner.visualize_data()
        rin.plt.close("all")
        assert (Path(output) / "Rin.png").is_file()
        assert (Path(output) / "rin_figure2_max.csv").is_file()
        with path.open(encoding="utf-8-sig", newline="") as file:
            rows = list(csv.reader(file))
        assert rows[1:] == [
            ["弛豫振荡峰", "114400", "-146.090", "100000", "3000000"],
            ["指定频点", "1000", "-128.360", "", ""],
            ["指定频点", "10000", "-145.751", "", ""],
            ["指定频点", "100000", "-148.223", "", ""],
            ["指定频点", "1000000", "-147.044", "", ""],
        ]
        text = popup.call_args.args[1]
        assert "-146.090 dBc/Hz @ 114400 Hz" in text
        for _, hz, value, _, _ in rows[2:]:
            assert f"x={hz} Hz 时, y={value} dBc/Hz" in text

        runner.gui = SimpleNamespace(_one_click_test=True)
        runner.ddx[0] = 999
        runner.ddy[0] = float("-inf")
        runner.visualize_data()
        rin.plt.close("all")
        popup.assert_called_once()
        with path.open(encoding="utf-8-sig", newline="") as file:
            rows = list(csv.reader(file))
        assert len(rows) == 6 and rows[2][1:3] == ["999", "无效数据"]
        assert any("x=999 Hz 时, y=无效数据" in line for line in logs)

        with patch("builtins.open", side_effect=PermissionError("文件被占用")):
            assert "114400 Hz" in runner._save_result_summary(output)
        assert "文件被占用" in logs[-1]
    print("RIN 结果 CSV 离线测试通过")


if __name__ == "__main__":
    main()
