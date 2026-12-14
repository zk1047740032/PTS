"""离线验证单频2的局部底噪、判峰边界和峰值表。"""

from __future__ import annotations

import csv
import sys
import tempfile
import threading
from dataclasses import replace
from pathlib import Path

import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from path_a.SingleFrequency2 import LocalPeakDetector, ScanRunner, ScanSettings


def main() -> None:
    """用模拟最大保持迹线验证单频2实际使用的判峰器，不连接仪器。"""
    with tempfile.TemporaryDirectory() as output:
        settings = ScanSettings("offline", "offline", output, (1064, 1065, 1063), (135,))
        runner = ScanRunner(settings, threading.Event(), threading.Event(), print, print)
        detector = runner.detector
        assert detector.side_points == 12
        x = np.linspace(0, 18e9, 101)
        y = np.full(101, -102.0)
        y[50] = -69.49
        peaks = detector.find(x, y)
        assert peaks == [(x[50], -69.49, -102.0)]
        _, _, path = detector.save_csv_png(x, y, peaks, output, "sample")
        with open(path, newline="") as file:
            row = next(csv.DictReader(file))
            assert float(row["NoiseFloor(dBm)"]) == -102.0

        # 远端低背景不能把局部仅突出 8 dB 的峰误报为 13 dB。
        y[30:71] = -97
        y[50] = -89
        assert detector.find(x, y) == []

        # 对称斜坡上叠加孤立尖峰，底噪应为中心位置的背景。
        y = -102.0 + (np.arange(101) - 50) * 0.2
        y[50] = -92.01
        assert detector.find(x, y) == []
        y[50] = -92
        assert detector.find(x, y) == [(x[50], -92.0, -102.0)]

        # 跳过两侧各 2 点时，左右中位数分别为 -103 和 -98。
        x = x[:25]
        y = np.array([-104.] * 5 + [-102.] * 5 + [-94., -93., -90., -93., -94.]
                     + [-97.] * 5 + [-99.] * 5)
        assert detector.find(x, y) == [(x[12], -90.0, -100.5)]
        no_skip = LocalPeakDetector(replace(settings, protection=0))
        assert no_skip.find(x, y) == []  # 邻近高点计入背景后，峰仅高出 9.5 dB。
        y[3] = -75
        # 左侧中位数从 -103 变为 -102，右侧仍为 -98。
        assert detector.find(x, y) == [(x[12], -90.0, -100.0)]
        assert detector.find(x[:-1], y[:-1]) == []

        # 底噪条件满足时，仍须独立满足 5 dB 显著性。
        y[:12], y[12], y[13:] = -110, -90, -95
        assert detector.find(x, y) == [(x[12], -90.0, -102.5)]
        y[13:] = -94
        assert detector.find(x, y) == []
    print("单频2局部底噪测试通过")


if __name__ == "__main__":
    main()
