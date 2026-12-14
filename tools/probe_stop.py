"""验证「停止」：中途叫停后，当前文件收尾、其余标为已取消、无孤儿 Word（T5.3 附加）。

    python tools/probe_stop.py --src <目录> --after 4
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from PIL import ImageGrab  # noqa: E402
from PySide6.QtCore import QTimer  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docconv.gui import theme  # noqa: E402
from docconv.gui.window import MainWindow  # noqa: E402
from docconv.models import JobKind  # noqa: E402
from docconv.util import procs  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True)
    ap.add_argument("--out", default=str(ROOT / "out_m5" / "stop_out"))
    ap.add_argument("--after", type=float, default=4.0, help="开始后多少秒点停止")
    ap.add_argument("--shot", default=str(ROOT / "out_m5" / "gui_stopped.png"))
    args = ap.parse_args()

    base = procs.snapshot()
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(theme.QSS)
    win = MainWindow()
    win.move(80, 60)
    win.show()
    win.set_sources([Path(args.src)])
    win.out_edit.setText(args.out)
    win._rescan()

    def start() -> None:
        win._start(JobKind.DOCX2PDF)
        print("已开始，共", win._plan.total if win._plan else 0)

    def stop() -> None:
        print(f"{args.after:.0f}s 后点停止，当前计数", win.model.counts())
        win._stop()

    def wrap_up() -> None:
        c = win.model.counts()
        print("停止后计数", c)
        print("汇总：", win.summary_label.text())
        left = {p: n for p, n in procs.spawned(base).items() if n == "winword.exe"}
        print("残留 winword：", left or "无")
        win.raise_(); win.activateWindow()
        time.sleep(1.2)
        geo = win.geometry()
        full = ImageGrab.grab()
        full.crop((geo.x() - 20, geo.y() - 20, geo.x() + geo.width() + 20,
                   geo.y() + geo.height() + 20)).save(args.shot)
        print("截图：", args.shot)
        app.quit()

    QTimer.singleShot(300, start)
    QTimer.singleShot(int(args.after * 1000), stop)
    QTimer.singleShot(int((args.after + 16) * 1000), wrap_up)
    rc = app.exec()
    time.sleep(1.0)
    left = {p: n for p, n in procs.spawned(base).items() if n == "winword.exe"}
    print("进程退出后残留：", left or "无")
    if left:
        procs.terminate(list(left))
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
