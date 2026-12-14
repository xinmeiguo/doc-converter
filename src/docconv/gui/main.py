"""GUI 入口（M5）。

**为什么界面不再碰 COM**：所有转换都在 `session` / `pipeline` 里，GUI 只负责
「选目录 → 显示结果」。同一套代码被 CLI 与 GUI 共用，两边结论不可能不一致。

启动：
    python -m docconv.gui
    python -m docconv.gui --verbose
"""

from __future__ import annotations

import argparse
import logging
import logging.handlers
import os
import sys
from pathlib import Path

from PySide6.QtGui import QFont, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import QApplication

from . import theme
from .window import MainWindow

log = logging.getLogger(__name__)


def _setup_logging(verbose: bool) -> None:
    """stderr 可能不存在（pythonw 启动时是 None），所以文件日志是主力。"""
    root = logging.getLogger()
    root.setLevel(logging.DEBUG if verbose else logging.INFO)
    fmt = logging.Formatter("%(asctime)s %(levelname)-7s %(name)s: %(message)s", "%H:%M:%S")

    if sys.stderr is not None:
        stream = logging.StreamHandler(sys.stderr)
        stream.setFormatter(fmt)
        stream.setLevel(logging.DEBUG if verbose else logging.INFO)
        root.addHandler(stream)

    try:
        folder = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "docconv"
        folder.mkdir(parents=True, exist_ok=True)
        fh = logging.handlers.RotatingFileHandler(
            folder / "gui.log", maxBytes=1_000_000, backupCount=2, encoding="utf-8"
        )
        fh.setFormatter(fmt)
        fh.setLevel(logging.DEBUG)
        root.addHandler(fh)
    except OSError:  # 只读环境/无权限目录：不因为写不了日志就打不开界面
        log.debug("日志文件不可用，仅输出到 stderr")


def _app_icon() -> QIcon:
    """程序图标：优先用 assets/docconv.ico（与 exe 图标同一份），缺失时退回自绘标记。

    用 .ico 而不是渲染 AppMark，是为了让任务栏/标题栏/Alt-Tab 与桌面快捷方式
    显示同一个图标——否则同一程序会出现两套视觉标识。
    """
    ico = Path(__file__).resolve().parent.parent / "assets" / "docconv.ico"
    if ico.is_file():
        icon = QIcon(str(ico))
        if not icon.isNull():
            return icon

    # 兜底：assets 缺失（手动拷贝源码目录）时仍有个标记，不至于任务栏是白纸
    from .widgets import AppMark

    pm = QPixmap(64, 64)
    pm.fill()
    p = QPainter(pm)
    mark = AppMark(64)
    mark.render(p, mark.rect().topLeft())
    p.end()
    return QIcon(pm)


def run(argv: list[str] | None = None) -> int:
    argv = list(sys.argv if argv is None else argv)
    parser = argparse.ArgumentParser(prog="docconv-gui", description="docconv 图形界面")
    parser.add_argument("-v", "--verbose", action="store_true", help="输出调试日志")
    args, qt_args = parser.parse_known_args(argv[1:])

    _setup_logging(args.verbose)

    app = QApplication([argv[0] if argv else "docconv", *qt_args])
    app.setApplicationName("docconv")
    app.setApplicationDisplayName("docconv")
    app.setOrganizationName("docconv")
    # Fusion：Windows 原生样式会把浅色系统配色带进深色界面，控件边缘全花
    app.setStyle("Fusion")
    app.setFont(QFont("Microsoft YaHei UI", 9))
    app.setStyleSheet(theme.QSS)
    app.setWindowIcon(_app_icon())

    win = MainWindow()
    win.show()
    log.info("界面已启动（PySide6）")
    return app.exec()
