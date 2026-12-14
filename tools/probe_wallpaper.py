"""用一张四象限高对比壁纸验证材质是否真的采样了桌面（测完恢复原壁纸）。

纯色桌面上「材质生效」与「一块死色」在像素上完全一样，没法判。换成对角高对比图案后：
  - 材质生效 → 窗口内出现**模糊后的色调分布**（左偏红、右偏蓝之类）；
  - 没生效   → 窗口内是均匀的 QSS 底色，与壁纸无关。
"""

from __future__ import annotations

import argparse
import ctypes
import sys
import time
import winreg
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from PIL import Image, ImageDraw, ImageGrab  # noqa: E402
from PySide6.QtCore import Qt, QTimer  # noqa: E402
from PySide6.QtWidgets import QApplication, QLabel, QVBoxLayout, QWidget  # noqa: E402

from docconv.gui import mica  # noqa: E402

W, H, X, Y = 820, 520, 380, 260
SPI_SETDESKWALLPAPER = 20
SPIF_UPDATEINIFILE, SPIF_SENDCHANGE = 0x01, 0x02


def _current_wallpaper() -> str | None:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\Desktop") as k:
            return winreg.QueryValueEx(k, "WallPaper")[0] or None
    except OSError:
        return None


def _set_wallpaper(path: str | None) -> None:
    ctypes.windll.user32.SystemParametersInfoW(
        SPI_SETDESKWALLPAPER, 0, path or "", SPIF_UPDATEINIFILE | SPIF_SENDCHANGE
    )


def _make_test_wallpaper(path: Path) -> None:
    w, h = 1920, 1080
    img = Image.new("RGB", (w, h), (20, 20, 20))
    d = ImageDraw.Draw(img)
    # 四象限：红 / 蓝 / 黄 / 绿，中间再叠细网格，便于看模糊与采样位置
    d.rectangle([0, 0, w // 2, h // 2], fill=(200, 40, 40))
    d.rectangle([w // 2, 0, w, h // 2], fill=(40, 60, 200))
    d.rectangle([0, h // 2, w // 2, h], fill=(220, 200, 40))
    d.rectangle([w // 2, h // 2, w, h], fill=(40, 160, 80))
    for i in range(0, w, 120):
        d.line([(i, 0), (i, h)], fill=(255, 255, 255), width=6)
    for j in range(0, h, 120):
        d.line([(0, j), (w, j)], fill=(255, 255, 255), width=6)
    img.save(path)


class Probe(QWidget):
    def __init__(self, alpha: int) -> None:
        super().__init__()
        self._alpha = alpha
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Window)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setGeometry(X, Y, W, H)
        lay = QVBoxLayout(self)
        lab = QLabel("材质探针 · 背后是四象限壁纸", self)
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


def img_mean(img):
    return tuple(round(v) for v in img.resize((1, 1), __import__("PIL").Image.Resampling.BOX).getpixel((0, 0)))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--backdrop", default="mica", choices=["mica", "acrylic", "wca", "none"])
    ap.add_argument("--alpha", type=int, default=0)
    ap.add_argument("--out", default=str(ROOT / "out_m5"))
    args = ap.parse_args()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    original = _current_wallpaper()
    wp = out / "test_wallpaper.png"
    _make_test_wallpaper(wp)
    _set_wallpaper(str(wp))
    time.sleep(1.2)

    app = QApplication(sys.argv)
    try:
        w = Probe(args.alpha)
        w.show()
        w.raise_()
        w.activateWindow()

        def shoot() -> None:
            how = "none" if args.backdrop == "none" else mica.apply(w, prefer=args.backdrop)
            time.sleep(1.0)
            full = ImageGrab.grab()
            tag = f"wp_{args.backdrop}_a{args.alpha}"
            full.save(out / f"probe_{tag}.png")
            full.crop((X, Y, X + W, Y + H)).save(out / f"probe_{tag}_crop.png")
            # 取样：窗口左右两半的平均色。壁纸左红右蓝，材质若采样就该跟着变
            crop = full.crop((X, Y, X + W, Y + H))
            half = crop.width // 2
            left = img_mean(crop.crop((0, 0, half, crop.height)))
            right = img_mean(crop.crop((half, 0, crop.width, crop.height)))
            print(f"{tag}: 生效={how} 左半均色={left} 右半均色={right}")
            app.quit()

        QTimer.singleShot(900, shoot)
        rc = app.exec()
    finally:
        _set_wallpaper(original)
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
