"""分段定位 GUI 冷启动的耗时（打包版诊断用）。

只回答一个问题：11 秒到底花在哪个 import 上。
每个阶段都打绝对耗时与增量，避免"看起来都差不多"。

    dist/docconv/runtime/python.exe ../../tools/probe_gui_stages.py   （在 dist/docconv 下执行）
"""

from __future__ import annotations

import sys
import time

_T = time.perf_counter()


def mark(label: str) -> None:
    global _T
    now = time.perf_counter()
    print(f"  +{now - _T:6.2f}s   {label}", flush=True)
    _T = now


mark("解释器就绪（含 docconv 包引导）")

import docconv  # noqa: E402,F401

mark("import docconv")

from PySide6.QtWidgets import QApplication  # noqa: E402

mark("import PySide6.QtWidgets")

from docconv.gui import theme  # noqa: E402

mark("import docconv.gui.theme")

from docconv.gui.window import MainWindow  # noqa: E402

mark("import docconv.gui.window（含 session→pipeline→engines）")

app = QApplication(sys.argv)  # noqa: E402
app.setStyle("Fusion")
app.setStyleSheet(theme.QSS)
mark("QApplication + QSS")

w = MainWindow()
mark("MainWindow 构造")

w.show()
app.processEvents()
app.processEvents()
w.grab()
mark("show + 两轮 processEvents + grab（首帧）")

# 再确认一下重量级依赖各自的导入代价
import cv2  # noqa: E402

mark("import cv2（若前面已由 pipeline 拉入，这里应接近 0）")

w.close()
print(f"\nPython {sys.version.split()[0]}  {sys.executable}")
print(f"sys.path: {len(sys.path)} 项")
