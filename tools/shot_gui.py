"""界面截图（验收留档用）。

用系统级 `ImageGrab` 而不是 Qt 的 `grab()`：后者只截 Qt 自己渲染的像素，
拿到的不是用户真正看到的画面。

**窗口先置顶再截**：桌面上常驻资源管理器/Word，会把手动抬起的窗口压回去；
而 Win+D 清场之后新建的窗口会被压在桌面层下面（实测截出来只有壁纸）。
置顶窗口是唯一稳定的做法，也不需要动用户桌面上的东西。

    python tools/shot_gui.py --src <目录> --out out_m5 --tag main
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from PIL import ImageGrab  # noqa: E402
from PySide6.QtCore import Qt, QTimer  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docconv.gui import theme  # noqa: E402
from docconv.gui.window import MainWindow  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=str(ROOT / "tests" / "golden"))
    ap.add_argument("--out", default=str(ROOT / "out_m5"))
    ap.add_argument("--tag", default="main")
    ap.add_argument("--run", action="store_true", help="开始转换后再截图")
    ap.add_argument("--wait", type=float, default=1.6)
    ap.add_argument("--maximize", action="store_true")
    ap.add_argument("--no-top", action="store_true", help="不置顶（默认置顶，免得被资源管理器压住）")
    args = ap.parse_args()

    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)

    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(theme.QSS)

    win = MainWindow()
    win.move(80, 60)  # 固定位置：默认位置可能落在屏幕外，裁剪会拿到负坐标
    if not args.no_top:
        # 改窗口标志会让窗口重建，所以必须在 show() 之前设
        win.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)
    win.show()
    win.set_sources([Path(args.src)])
    win.out_edit.setText(str(out_dir / f"gui_out_{args.tag}"))
    win._rescan()
    if args.maximize:
        QTimer.singleShot(200, win.toggle_maximized)

    def shoot() -> None:
        geo = win.geometry()
        # 桌面上常有资源管理器/Word 挡着，必须先抬到最前再截，否则截到的是别人的窗口
        win.raise_()
        win.activateWindow()
        win.repaint()
        app.processEvents()
        time.sleep(0.6)
        full = ImageGrab.grab()
        full.save(out_dir / f"gui_{args.tag}_full.png")
        # 150% 缩放下 geometry 是逻辑坐标，系统截图是物理像素，必须乘 dpr
        dpr = win.devicePixelRatioF()
        left = max(0, min(full.width - 2, int(geo.x() * dpr) - 20))
        top = max(0, min(full.height - 2, int(geo.y() * dpr) - 20))
        right = min(full.width, int((geo.x() + geo.width()) * dpr) + 20)
        bottom = min(full.height, int((geo.y() + geo.height()) * dpr) + 20)
        if right - left < 100 or bottom - top < 100:
            print(f"窗口几何异常 {geo}，退回整屏")
            full.save(out_dir / f"gui_{args.tag}.png")
        else:
            full.crop((left, top, right, bottom)).save(out_dir / f"gui_{args.tag}.png")
        print("截图：", out_dir / f"gui_{args.tag}.png", "窗口几何", geo)
        win.hide()
        app.quit()

    if args.run:
        from docconv.models import JobKind

        # 目录里是 docx 就点 DOCX → PDF，否则点 PDF → DOCX
        direction = JobKind.DOCX2PDF if (win._plan and win._plan.docx_count) else JobKind.PDF2DOCX
        QTimer.singleShot(400, lambda: win._start(direction))
    QTimer.singleShot(int(args.wait * 1000), shoot)
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
