"""M5 出口验收：用**鼠标点击**（QTest 真实事件）跑完 20 份，全程不碰命令行。

这不是 `_start()` 直调——那样测不到「按钮是否连对、点击态是否正确」。
`QTest.mouseClick` 发的是真实的 QMouseEvent，走的是和用户一模一样的那条链路。
"""

from __future__ import annotations

import argparse
import shutil
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from PIL import ImageGrab  # noqa: E402
from PySide6.QtCore import Qt, QTimer  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docconv.gui import theme  # noqa: E402
from docconv.gui.window import MainWindow  # noqa: E402
from docconv.util import procs  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True, help="20 份 docx 所在目录")
    ap.add_argument("--out", default=str(ROOT / "out_m5" / "e2e_out"))
    ap.add_argument("--shot", default=str(ROOT / "out_m5" / "gui_e2e.png"))
    ap.add_argument("--limit", type=int, default=20)
    args = ap.parse_args()

    out = Path(args.out)
    if out.exists():
        shutil.rmtree(out, ignore_errors=True)

    base = procs.snapshot()
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(theme.QSS)

    win = MainWindow()
    win.move(80, 60)
    # 置顶：桌面上常驻的 Explorer/Word 会把窗口压到后面，截图就拍到别人的窗口
    win.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)
    win.show()
    win.set_sources([Path(args.src)])
    win.out_edit.setText(str(out))
    win._rescan()
    total = win._plan.total if win._plan else 0
    print(f"界面统计：共 {total} 个（{win.stat_label.text()}）")
    if total == 0:
        return 2

    # 点哪个按钮由输入决定：目录里是 docx 就点 DOCX → PDF，否则点 PDF → DOCX
    run_btn = win.btn_docx if (win._plan and win._plan.docx_count) else win.btn_pdf
    direction = "DOCX → PDF" if run_btn is win.btn_docx else "PDF → DOCX"

    t0 = time.perf_counter()
    QTest.mouseClick(run_btn, Qt.MouseButton.LeftButton)
    print(f"已用鼠标左键点击「{direction}」，运行中 =", win._is_running())

    ticks = {"n": 0}

    def poll() -> None:
        ticks["n"] += 1
        if win._is_running():
            if ticks["n"] % 20 == 0:
                print("  进度", win.progress_label.text(), "|", win.result_header.hint.text())
            QTimer.singleShot(500, poll)   # 忘了这一句就只轮询一次，脚本会一直挂到超时
            return
        # 线程刚退出时 finished 可能还没处理完，再等一拍
        QTimer.singleShot(700, finish)

    def finish() -> None:
        elapsed = time.perf_counter() - t0
        c = win.model.counts()
        print(f"跑完 {c['total']} 个：成功 {c['ok']} 失败 {c['failed']} "
              f"跳过 {c['skipped']} 已取消 {c['cancelled']} 用时 {elapsed:.1f}s")
        print("引擎：", win.result_header.hint.text())
        print("汇总：", win.summary_label.text())
        left = {p: n for p, n in procs.spawned(base).items() if n in ("winword.exe", "wps.exe")}
        print("残留 COM 进程：", left or "无")
        win.raise_(); win.activateWindow()
        time.sleep(1.0)
        geo = win.geometry()
        ImageGrab.grab().crop(
            (max(0, geo.x() - 20), max(0, geo.y() - 20),
             geo.x() + geo.width() + 20, geo.y() + geo.height() + 20)
        ).save(args.shot)
        print("截图：", args.shot)
        app.quit()

    QTimer.singleShot(600, poll)
    rc = app.exec()
    time.sleep(0.8)
    left = {p: n for p, n in procs.spawned(base).items() if n in ("winword.exe", "wps.exe")}
    print("退出后残留：", left or "无")
    if left:
        procs.terminate(list(left))
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
