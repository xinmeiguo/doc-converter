"""在「桌面裸露」状态下测材质（T5.6 判据：窗口背景真的能透出桌面）。

为什么需要这个：DWM 的 Mica/Acrylic 采样的是**壁纸**，不是窗口后面的其他程序。
在普通桌面上叠窗测试，背后往往是浏览器/终端，材质会退化成一块纯色，
看上去像「没生效」——这是个会把人带偏的假象（实测踩过）。

做法：先发 Win+D 显示桌面 → 再显示探针窗口 → 截屏。结束时再发一次 Win+D 恢复原状。
"""

from __future__ import annotations

import argparse
import ctypes
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(Path(__file__).resolve().parent))  # tools/：材质探针模块就在同目录

from PIL import ImageGrab
from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import QApplication, QLabel, QVBoxLayout, QWidget

import mica_probe as mica  # 材质探针实现（不进交付包，见 ADR-016）

W, H, X, Y = 820, 520, 380, 260
VK_LWIN, VK_D = 0x5B, 0x44


def _tap_win_d() -> None:
    u = ctypes.windll.user32
    u.keybd_event(VK_LWIN, 0, 0, 0)
    u.keybd_event(VK_D, 0, 0, 0)
    u.keybd_event(VK_D, 0, 2, 0)
    u.keybd_event(VK_LWIN, 0, 2, 0)


class Probe(QWidget):
    def __init__(self, alpha: int) -> None:
        super().__init__()
        self._alpha = alpha
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Window)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setGeometry(X, Y, W, H)
        lay = QVBoxLayout(self)
        lab = QLabel("材质探针 · 背后是桌面壁纸", self)
        lab.setAlignment(Qt.AlignCenter)
        lab.setStyleSheet("color: #ffffff; font-size: 20px; background: transparent;")
        lay.addWidget(lab)

    def paintEvent(self, evt) -> None:  # noqa: N802
        from PySide6.QtGui import QColor, QPainter

        if self._alpha > 0:
            p = QPainter(self)
            p.setRenderHint(QPainter.Antialiasing)
            p.setBrush(QColor(24, 24, 28, self._alpha))
            p.setPen(Qt.NoPen)
            p.drawRoundedRect(self.rect(), 16, 16)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--backdrop", default="mica", choices=["mica", "acrylic", "none"])
    ap.add_argument("--alpha", type=int, default=0)
    ap.add_argument("--out", default=str(ROOT / "out_m5"))
    args = ap.parse_args()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    app = QApplication(sys.argv)
    _tap_win_d()  # 先露桌面
    w = Probe(args.alpha)

    def stage2() -> None:
        w.show()
        w.raise_()
        w.activateWindow()
        QTimer.singleShot(800, stage3)

    def stage3() -> None:
        how = "none" if args.backdrop == "none" else mica.apply(
            w, prefer="mica" if args.backdrop == "mica" else "acrylic"
        )
        time.sleep(1.0)
        full = ImageGrab.grab()
        tag = f"desk_{args.backdrop}_a{args.alpha}"
        full.save(out / f"probe_{tag}.png")
        full.crop((X, Y, X + W, Y + H)).save(out / f"probe_{tag}_crop.png")
        print(f"{tag}: 实际生效={how} -> {out / f'probe_{tag}_crop.png'}")
        # 壁纸区域作为参照：取样窗口同一位置、但当前被窗口挡住，用最小化后的另一张图对比
        app.quit()

    QTimer.singleShot(900, stage2)
    rc = app.exec()
    _tap_win_d()  # 恢复用户的窗口
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
