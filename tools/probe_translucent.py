"""量化「半透明自绘玻璃确实透出桌面」——ADR-016 的判据脚本。

**为什么需要这个探针**：窗口底 `alpha=246` 只让约 3.5% 的壁纸渗进来，在纯色壁纸上肉眼
完全看不出来。必须换一张**左右高对比**的壁纸，再对窗口左右两半分别取均色：
  - 真半透明 → 左右均色被壁纸染色，差值 > 0；
  - 其实不透明 → 左右均色相同，差值为 0。

**三档对照（同一窗口、同一位置，只改 alpha）**：
  - `alpha=0`   ：完全不画底 → 桌面原样透出，差值应≈基线（证明采样管线本身没问题）
  - `alpha=246` ：生产配置 → 差值应明显大于 0 但远小于基线
  - `alpha=255` ：不透明对照 → 差值应≈0（证明差值确实来自 alpha，不是窗口内容的左右差异）

流程（结束恢复原壁纸）：存原壁纸 → 换四象限测试图 → 注册表读回确认 → 先截桌面取基线
→ 逐个 alpha 截窗口 → 恢复壁纸 → 打印全部数字。

用法：
  .venv\\Scripts\\python.exe tools/probe_translucent.py
"""

from __future__ import annotations

import ctypes
import sys
import time
import winreg
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from PIL import Image, ImageDraw, ImageGrab  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

SPI_SETDESKWALLPAPER = 20
SPIF_UPDATEINIFILE, SPIF_SENDCHANGE = 0x01, 0x02

# 探针窗口位置与尺寸（不含阴影留白）
WX, WY, WW, WH = 260, 200, 860, 560


def _wallpaper_path() -> str | None:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\Desktop") as k:
            return winreg.QueryValueEx(k, "WallPaper")[0] or None
    except OSError:
        return None


def _set_wallpaper(path: str | None) -> None:
    ctypes.windll.user32.SystemParametersInfoW(
        SPI_SETDESKWALLPAPER, 0, path or "", SPIF_UPDATEINIFILE | SPIF_SENDCHANGE
    )


def _make_quadrant(path: Path) -> None:
    w, h = 1920, 1080
    img = Image.new("RGB", (w, h), (20, 20, 20))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, w // 2, h // 2], fill=(200, 40, 40))     # 左上 红
    d.rectangle([w // 2, 0, w, h // 2], fill=(40, 60, 200))    # 右上 蓝
    d.rectangle([0, h // 2, w // 2, h], fill=(220, 200, 40))   # 左下 黄
    d.rectangle([w // 2, h // 2, w, h], fill=(40, 160, 80))    # 右下 绿
    img.save(path)


_VK_LWIN, _VK_D = 0x5B, 0x44


def _toggle_desktop() -> None:
    """Win+D：把桌面上所有窗口最小化（再按一次还原）。

    **必须做这一步**：桌面上常驻着资源管理器/Word 窗口，采样区会被它们盖住，
    截出来全是白底文档——第一版探针就是这么拿到「左右完全一致」的假阴性。
    """
    u = ctypes.windll.user32
    u.keybd_event(_VK_LWIN, 0, 0, 0)
    u.keybd_event(_VK_D, 0, 0, 0)
    u.keybd_event(_VK_D, 0, 2, 0)
    u.keybd_event(_VK_LWIN, 0, 2, 0)


def _mean(img: Image.Image) -> tuple[int, int, int]:
    px = img.resize((1, 1), Image.Resampling.BOX).getpixel((0, 0))
    return tuple(round(v) for v in px)  # type: ignore[return-value]


def _sample(tag: str, shot: Image.Image, box: tuple[int, int, int, int]) -> dict:
    """把采样区左右各取一半，返回两侧均色与左右最大差。"""
    crop = shot.crop(box)
    half = crop.width // 2
    left = _mean(crop.crop((0, 0, half, crop.height)))
    right = _mean(crop.crop((half, 0, crop.width, crop.height)))
    diff = max(abs(a - b) for a, b in zip(left, right))
    print(f"  {tag:<18} 左={left}  右={right}  左右最大差={diff}")
    return {"left": left, "right": right, "diff": diff}


def main() -> int:
    out = ROOT / "out_m5"
    out.mkdir(exist_ok=True)
    quad = out / "test_wallpaper_quad.png"
    _make_quadrant(quad)

    original = _wallpaper_path()
    print(f"原壁纸 = {original}")
    _set_wallpaper(str(quad))
    time.sleep(1.6)
    back = _wallpaper_path()
    print(f"壁纸写入 = {quad}")
    print(f"注册表读回 = {back}   一致 = {Path(back or '').name == quad.name}")

    app = QApplication(sys.argv)
    from docconv.gui import theme
    from docconv.gui.frameless import GlassWindow

    # 采样框：窗口内区域（跳过 SHADOW 留白），左右跨越红/蓝分界
    box = (WX + 16, WY + 16, WX + WW - 16, WY + WH - 16)
    results: dict[str, dict] = {}

    try:
        # -------- 基线：把桌面露出来，直接截壁纸（证明壁纸真的在画）
        _toggle_desktop()
        time.sleep(1.2)
        base = ImageGrab.grab()
        base.save(out / "translucent_baseline.png")
        print("基线（纯桌面，无窗口）：")
        results["baseline"] = _sample("baseline", base, box)

        # -------- 三档 alpha
        win = GlassWindow()
        win.resize(WW, WH)
        win.move(WX, WY)
        win.raise_()
        win.activateWindow()
        win.show()
        app.processEvents()
        time.sleep(1.0)

        for alpha in (0, 246, 255):
            theme.WINDOW_BG = (22, 24, 30, alpha)
            win.repaint()
            app.processEvents()
            time.sleep(0.9)
            shot = ImageGrab.grab()
            shot.save(out / f"translucent_a{alpha}.png")
            shot.crop(box).save(out / f"translucent_a{alpha}_crop.png")
            print(f"alpha={alpha}:")
            results[f"a{alpha}"] = _sample(f"a{alpha}", shot, box)

        # -------- 真实主窗口（内容层压上后是否仍透）——只截图，不取数
        from docconv.gui.window import MainWindow

        theme.WINDOW_BG = (22, 24, 30, 246)
        mw = MainWindow()
        mw.resize(WW, WH)
        mw.move(WX, WY)
        mw.raise_()
        mw.activateWindow()
        mw.show()
        app.processEvents()
        time.sleep(1.4)
        ImageGrab.grab().save(out / "translucent_mainwindow.png")
        print("已保存 translucent_mainwindow.png（真实主窗口，含卡片与表格）")
        mw.close()
    finally:
        _toggle_desktop()  # 还原用户原来的窗口
        _set_wallpaper(original)
        time.sleep(1.0)
        print(f"已恢复壁纸，读回 = {_wallpaper_path()}")

    print("\n汇总：左右最大差")
    for k in ("baseline", "a0", "a246", "a255"):
        if k in results:
            print(f"  {k:<9} = {results[k]['diff']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
