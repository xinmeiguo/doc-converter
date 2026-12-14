"""细分 QApplication 初始化的三段耗时，并打印 Qt 的插件搜索路径。

背景：打包版 GUI 冷启动要 11 s，其中 `QApplication(...)` 一项占 9.85 s（venv 4.0 s）。
本脚本把这段切成三步，并顺带输出 libraryPaths —— 若路径为空或指向不存在的目录，
Qt 就会去别处瞎找，这是「同一个 Qt 两个耗时」的常见原因。

    runtime\\python.exe tools/probe_qt_init.py
"""

from __future__ import annotations

import os
import sys
import time

_T = time.perf_counter()


def mark(label: str) -> None:
    global _T
    now = time.perf_counter()
    print(f"  +{now - _T:6.2f}s   {label}", flush=True)
    _T = now


mark("解释器就绪")

from PySide6.QtCore import QLibraryInfo  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

mark("import PySide6")

print("\n导入后 Qt 报告的路径：")
for key in ("PrefixPath", "PluginsPath", "LibrariesPath", "TranslationsPath"):
    attr = getattr(QLibraryInfo.LibraryPath, key)
    print(f"  {key:<18}{QLibraryInfo.path(attr)}")
print(f"  QT_PLUGIN_PATH env = {os.environ.get('QT_PLUGIN_PATH') or '（未设置）'}")
print(f"  QT_QPA_PLATFORM   = {os.environ.get('QT_QPA_PLATFORM') or '（未设置）'}\n")

app = QApplication(sys.argv)
mark("QApplication（含平台插件加载）")

print("\n创建后的 plugin/library 路径：")
for p in app.libraryPaths():
    exists = "存在" if os.path.isdir(p) else "不存在"
    print(f"  {p}   [{exists}]")

app.setStyle("Fusion")
mark('setStyle("Fusion")')

from docconv.gui import theme  # noqa: E402

app.setStyleSheet(theme.QSS)
mark(f"setStyleSheet（{len(theme.QSS)} 字符）")

# 字体库：QApplication 之后才可用，单独计时看是否被算进了上一步
from PySide6.QtGui import QFontDatabase  # noqa: E402

families = QFontDatabase.families()
mark(f"QFontDatabase.families() → {len(families)} 项")

print(f"\nPython {sys.version.split()[0]}  {sys.executable}")
OS_VER = sys.getwindowsversion()
print(f"Windows {OS_VER.major}.{OS_VER.minor} build {OS_VER.build}")
