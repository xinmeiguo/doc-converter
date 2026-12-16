"""材质终极对照实验（T5.6 留档）：确认壁纸真的换成四象限，且在桌面裸露状态下测。

流程：设壁纸 → 读回注册表校验 → Win+D 露桌面 → 截一张「无窗」基准 → 显示探针窗口并施材质
→ 截「有窗」→ 恢复壁纸与桌面。

判据：
  - 有窗图里窗口内若出现**四色的模糊分布** → 材质采样了壁纸（Mica 的正常行为）；
  - 若是均匀深灰 → 材质把壁纸完全挡死（不透明）；
  - 若与无窗基准几乎一致 → 材质没生效，窗口只是纯透明。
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
sys.path.insert(0, str(Path(__file__).resolve().parent))  # tools/：材质探针模块就在同目录

from PIL import Image, ImageDraw, ImageGrab
from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import QApplication, QLabel, QVBoxLayout, QWidget

import mica_probe as mica  # 材质探针实现（不进交付包，见 ADR-016）

W, H, X, Y = 820, 520, 380, 260
SPI_SETDESKWALLPAPER = 20
VK_LWIN, VK_D = 0x5B, 0x44


def current_wallpaper() -> str | None:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\Desktop") as k:
            return winreg.QueryValueEx(k, "WallPaper")[0] or None
    except OSError:
        return None


def set_wallpaper(path: str | None) -> None:
    ctypes.windll.user32.SystemParametersInfoW(
        SPI_SETDESKWALLPAPER, 0, path or "", 0x01 | 0x02
    )


def tap_win_d() -> None:
    u = ctypes.windll.user32
    u.keybd_event(VK_LWIN, 0, 0, 0)
    u.keybd_event(VK_D, 0, 0, 0)
    u.keybd_event(VK_D, 0, 2, 0)
    u.keybd_event(VK_LWIN, 0, 2, 0)


def make_wallpaper(path: Path) -> None:
    w, h = 1920, 1080
    img = Image.new("RGB", (w, h), (20, 20, 20))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, w // 2, h // 2], fill=(220, 30, 30))       # 左上 红
    d.rectangle([w // 2, 0, w, h // 2], fill=(30, 60, 220))       # 右上 蓝
    d.rectangle([0, h // 2, w // 2, h], fill=(235, 210, 30))      # 左下 黄
    d.rectangle([w // 2, h // 2, w, h], fill=(30, 170, 80))       # 右下 绿
    img.save(path)


class Probe(QWidget):
    def __init__(self, alpha: int) -> None:
        super().__init__()
        self._alpha = alpha
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Window)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setGeometry(X, Y, W, H)
        lay = QVBoxLayout(self)
        lab = QLabel("材质探针", self)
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


def mean_of(img: Image.Image) -> tuple[int, ...]:
    return tuple(round(v) for v in img.resize((1, 1), Image.Resampling.BOX).getpixel((0, 0)))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--backdrop", default="mica", choices=["mica", "acrylic", "wca", "none"])
    ap.add_argument("--alpha", type=int, default=0)
    ap.add_argument("--out", default=str(ROOT / "out_m5"))
    args = ap.parse_args()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    original = current_wallpaper()
    wp = out / "test_wallpaper.png"
    make_wallpaper(wp)
    set_wallpaper(str(wp))
    time.sleep(1.5)
    now = current_wallpaper()
    print(f"壁纸设置：{'成功' if now and Path(now).name == wp.name else '失败'}（当前 {now}）")

    app = QApplication(sys.argv)
    tag = f"final_{args.backdrop}_a{args.alpha}"
    try:
        def stage_desktop() -> None:
            tap_win_d()
            QTimer.singleShot(1200, shoot_desktop)

        def shoot_desktop() -> None:
            desk = ImageGrab.grab()
            desk.save(out / f"probe_{tag}_desktop.png")
            print("桌面基准图均色(窗口区域)：", mean_of(desk.crop((X, Y, X + W, Y + H))))
            w.show()
            w.raise_()
            w.activateWindow()
            QTimer.singleShot(900, shoot_window)

        def shoot_window() -> None:
            how = "none" if args.backdrop == "none" else mica.apply(w, prefer=args.backdrop)
            time.sleep(1.0)
            shot = ImageGrab.grab()
            shot.save(out / f"probe_{tag}.png")
            crop = shot.crop((X, Y, X + W, Y + H))
            crop.save(out / f"probe_{tag}_crop.png")
            # 四象限均色：左上/右上/左下/右下，看材质是否跟着壁纸分区走
            hw, hh = crop.width // 2, crop.height // 2
            quads = [
                mean_of(crop.crop((0, 0, hw, hh))),
                mean_of(crop.crop((hw, 0, crop.width, hh))),
                mean_of(crop.crop((0, hh, hw, crop.height))),
                mean_of(crop.crop((hw, hh, crop.width, crop.height))),
            ]
            print(f"{tag}: 生效={how}")
            print("  窗口内四象限均色：", quads)
            spread = max(max(c) for c in quads) - min(min(c) for c in quads)
            hint = "有色调分化(材质在采样)" if spread > 24 else "均匀(材质不透明或未生效)"
            print(f"  通道极差={spread} → {hint}")
            app.quit()

        w = Probe(args.alpha)
        QTimer.singleShot(100, stage_desktop)
        rc = app.exec()
    finally:
        set_wallpaper(original)
        tap_win_d()  # 恢复用户原来的窗口
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
