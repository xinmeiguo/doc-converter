"""验证 Mica 的正确配方：无边框 + DwmExtendFrameIntoClientArea + 不设 WA_TranslucentBackground。

假设（待验证）：`WA_TranslucentBackground` 让 Qt 在 Windows 上创建分层窗口，分层窗口被 DWM
跳过 backdrop 合成，于是材质设了也白设。正确做法是让 DWM 拥有整个客户区
（`DwmExtendFrameIntoClientArea(-1,-1,-1,-1)`），Qt 只负责在上面画内容。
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
VK_LWIN, VK_D = 0x5B, 0x44


class _Margins(ctypes.Structure):
    _fields_ = [("l", ctypes.c_int), ("r", ctypes.c_int), ("t", ctypes.c_int), ("b", ctypes.c_int)]


def current_wallpaper():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\Desktop") as k:
            return winreg.QueryValueEx(k, "WallPaper")[0] or None
    except OSError:
        return None


def set_wallpaper(path):
    ctypes.windll.user32.SystemParametersInfoW(20, 0, path or "", 3)


def tap_win_d():
    u = ctypes.windll.user32
    u.keybd_event(VK_LWIN, 0, 0, 0)
    u.keybd_event(VK_D, 0, 0, 0)
    u.keybd_event(VK_D, 0, 2, 0)
    u.keybd_event(VK_LWIN, 0, 2, 0)


def make_wallpaper(path: Path):
    w, h = 1920, 1080
    img = Image.new("RGB", (w, h), (20, 20, 20))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, w // 2, h // 2], fill=(220, 30, 30))
    d.rectangle([w // 2, 0, w, h // 2], fill=(30, 60, 220))
    d.rectangle([0, h // 2, w // 2, h], fill=(235, 210, 30))
    d.rectangle([w // 2, h // 2, w, h], fill=(30, 170, 80))
    img.save(path)


def extend_glass(hwnd: int) -> bool:
    m = _Margins(-1, -1, -1, -1)
    hr = ctypes.windll.dwmapi.DwmExtendFrameIntoClientArea(hwnd, ctypes.byref(m))
    return hr == 0


def mean_of(img):
    return tuple(round(v) for v in img.resize((1, 1), Image.Resampling.BOX).getpixel((0, 0)))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--variant", default="no-translucent", choices=["no-translucent", "translucent"])
    ap.add_argument("--out", default=str(ROOT / "out_m5"))
    args = ap.parse_args()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    original = current_wallpaper()
    wp = out / "test_wallpaper.png"
    make_wallpaper(wp)
    set_wallpaper(str(wp))
    time.sleep(1.5)

    app = QApplication(sys.argv)
    w = QWidget()
    w.setWindowFlags(Qt.FramelessWindowHint | Qt.Window)
    if args.variant == "translucent":
        w.setAttribute(Qt.WA_TranslucentBackground)
    w.setGeometry(X, Y, W, H)
    lay = QVBoxLayout(w)
    lab = QLabel("Mica 正确配方探针", w)
    lab.setAlignment(Qt.AlignCenter)
    lab.setStyleSheet("color: #ffffff; font-size: 20px; background: transparent;")
    lay.addWidget(lab)

    tag = f"recipe_{args.variant}"

    def stage() -> None:
        tap_win_d()
        QTimer.singleShot(1200, shoot_desktop)

    def shoot_desktop() -> None:
        ImageGrab.grab().save(out / f"probe_{tag}_desktop.png")
        w.show()
        w.raise_()
        w.activateWindow()
        QTimer.singleShot(900, shoot_window)

    def shoot_window() -> None:
        hwnd = int(w.winId())
        ext = extend_glass(hwnd)
        how = mica.apply(w, prefer="mica")
        time.sleep(1.0)
        shot = ImageGrab.grab()
        shot.save(out / f"probe_{tag}.png")
        crop = shot.crop((X, Y, X + W, Y + H))
        crop.save(out / f"probe_{tag}_crop.png")
        hw, hh = crop.width // 2, crop.height // 2
        quads = [
            mean_of(crop.crop((0, 0, hw, hh))),
            mean_of(crop.crop((hw, 0, crop.width, hh))),
            mean_of(crop.crop((0, hh, hw, crop.height))),
            mean_of(crop.crop((hw, hh, crop.width, crop.height))),
        ]
        print(f"{tag}: extend_glass={ext} 材质={how}")
        print("  四象限均色：", quads)
        app.quit()

    QTimer.singleShot(100, stage)
    try:
        rc = app.exec()
    finally:
        set_wallpaper(original)
        tap_win_d()
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
