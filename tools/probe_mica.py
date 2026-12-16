"""窗口材质实测探针（仅供验收留档，不参与运行时）。

    python tools/probe_mica.py --backdrop mica    --alpha 0
    python tools/probe_mica.py --backdrop acrylic --alpha 0
    python tools/probe_mica.py --backdrop none    --alpha 0

判据不是「看着像玻璃」：**alpha=0 时窗口内若仍看不到桌面，说明材质层把桌面挡住了**
（Mica 就是不透明材质）；若桌面清晰可见，说明材质没接管（或该材质本身是透明模糊）。
"""

from __future__ import annotations

import argparse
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

W, H, X, Y = 760, 500, 320, 240


class Probe(QWidget):
    def __init__(self, alpha: int) -> None:
        super().__init__()
        self._alpha = alpha
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Window)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setGeometry(X, Y, W, H)
        lay = QVBoxLayout(self)
        lab = QLabel("材质探针 · 背景应能透出壁纸", self)
        lab.setAlignment(Qt.AlignCenter)
        lab.setStyleSheet("color: #ffffff; font-size: 20px; background: transparent;")
        lay.addWidget(lab)

    def paintEvent(self, evt) -> None:  # noqa: N802
        from PySide6.QtGui import QColor, QPainter

        if self._alpha > 0:  # alpha=0 时完全不画底，只剩 DWM 的材质
            p = QPainter(self)
            p.setRenderHint(QPainter.Antialiasing)
            p.setBrush(QColor(24, 24, 28, self._alpha))
            p.setPen(Qt.NoPen)
            p.drawRoundedRect(self.rect(), 16, 16)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--backdrop", default="mica", choices=["mica", "acrylic", "none"])
    ap.add_argument("--alpha", type=int, default=0, help="QSS 底色不透明度 0-255")
    ap.add_argument("--out", default=str(ROOT / "out_m5"))
    args = ap.parse_args()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    app = QApplication(sys.argv)
    w = Probe(args.alpha)
    w.show()
    w.raise_()
    w.activateWindow()

    def shoot() -> None:
        how = "none"
        if args.backdrop != "none":
            how = mica.apply(w, prefer="mica" if args.backdrop == "mica" else "acrylic")
        time.sleep(0.9)
        full = ImageGrab.grab()
        tag = f"{args.backdrop}_a{args.alpha}"
        full.save(out / f"probe_{tag}.png")
        full.crop((X, Y, X + W, Y + H)).save(out / f"probe_{tag}_crop.png")
        print(f"{tag}: 实际生效={how} -> {out / f'probe_{tag}_crop.png'}")
        app.quit()

    QTimer.singleShot(700, shoot)
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
