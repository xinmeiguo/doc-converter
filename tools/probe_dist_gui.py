"""验证绿色版的 GUI 能否被 pythonw 真正拉起来，并测「双击到看见窗口」的耗时。

为什么不能只看进程还活着：pythonw.exe 没有控制台，进程活着只说明解释器起来了，
窗口可能根本没画出来（PySide6 缺插件时典型表现就是进程占着 CPU 却什么都不显示）。

判据用 Win32 窗口枚举：找到属于该 PID 的**可见**顶层窗口才算成功，同时拿到它的
矩形用于截图。这个判据与用户看到的完全一致。

    python tools/probe_dist_gui.py --dist dist/docconv
"""

from __future__ import annotations

import argparse
import ctypes
import subprocess
import sys
import time
from ctypes import wintypes
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

_user32 = ctypes.windll.user32
WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)


def find_windows(pid: int) -> list[tuple[int, int, int, int, int, str]]:
    """返回该进程的可见顶层窗口：[(hwnd, left, top, right, bottom, title)]。"""
    found: list[tuple[int, int, int, int, int, str]] = []

    def cb(hwnd, _lparam):
        if not _user32.IsWindowVisible(hwnd):
            return True
        owner = wintypes.DWORD()
        _user32.GetWindowThreadProcessId(hwnd, ctypes.byref(owner))
        if owner.value != pid:
            return True
        rect = wintypes.RECT()
        if not _user32.GetWindowRect(hwnd, ctypes.byref(rect)):
            return True
        w = rect.right - rect.left
        h = rect.bottom - rect.top
        if w < 200 or h < 150:  # 跳过 Qt 的内部辅助窗口
            return True
        n = _user32.GetWindowTextLengthW(hwnd)
        buf = ctypes.create_unicode_buffer(n + 1)
        _user32.GetWindowTextW(hwnd, buf, n + 1)
        found.append((hwnd, rect.left, rect.top, rect.right, rect.bottom, buf.value))
        return True

    _user32.EnumWindows(WNDENUMPROC(cb), 0)
    return found


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dist", default=str(ROOT / "dist" / "docconv"))
    ap.add_argument("--exe", default="pythonw.exe", help="runtime 下的可执行文件名（对比不同 exe 用）")
    ap.add_argument("--timeout", type=float, default=15.0)
    ap.add_argument("--shot", default=str(ROOT / "out_m6" / "dist_gui.png"))
    args = ap.parse_args()

    dist = Path(args.dist).resolve()
    pythonw = dist / "runtime" / args.exe
    if not pythonw.is_file():
        raise SystemExit(f"找不到 {pythonw}")

    env = {
        "SystemRoot": r"C:\Windows",
        "WINDIR": r"C:\Windows",
        "PATH": r"C:\Windows\system32;C:\Windows",
        "TEMP": str(Path.home() / "AppData" / "Local" / "Temp"),
        "TMP": str(Path.home() / "AppData" / "Local" / "Temp"),
        "USERPROFILE": str(Path.home()),
        "LOCALAPPDATA": str(Path.home() / "AppData" / "Local"),
        "APPDATA": str(Path.home() / "AppData" / "Roaming"),
    }

    print(f"启动 {pythonw} -m docconv.gui")
    t0 = time.perf_counter()
    proc = subprocess.Popen(
        [str(pythonw), "-m", "docconv.gui"],
        cwd=str(dist),
        env=env,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    print(f"  PID {proc.pid}")

    win = None
    while time.perf_counter() - t0 < args.timeout:
        if proc.poll() is not None:
            print(f"  [失败] 进程在 {(time.perf_counter() - t0):.2f}s 就退出了（退出码 {proc.returncode}）")
            log = Path(env["LOCALAPPDATA"]) / "docconv" / "startup-error.log"
            if log.is_file():
                print("  startup-error.log 末尾：")
                print("\n".join(log.read_text(encoding="utf-8", errors="replace").splitlines()[-12:]))
            return 2
        wins = find_windows(proc.pid)
        if wins:
            win = wins[0]
            break
        time.sleep(0.05)

    if win is None:
        print(f"  [失败] {args.timeout}s 内没有出现可见窗口")
        proc.terminate()
        return 3

    dt = time.perf_counter() - t0
    hwnd, left, top, right, bottom, title = win
    print(
        f"  [成功] 窗口出现：{dt:.2f}s  hwnd=0x{hwnd:X} 标题={title!r} "
        f"区域=({left},{top})-({right},{bottom})"
    )

    # 临时置顶再截图：桌面上常驻的其它窗口（例如 Siemens Teamcenter 登录框）会盖住
    # 采样区，拿到的是别人的画面。置顶只影响这一个进程、截图后立即撤销，不碰用户桌面。
    HWND_TOPMOST, HWND_NOTOPMOST = -1, -2
    SWP_NOMOVE, SWP_NOSIZE, SWP_SHOWWINDOW = 0x0002, 0x0004, 0x0040
    _user32.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW)
    _user32.SetForegroundWindow(hwnd)

    time.sleep(1.2)  # 等一帧稳定（Qt 首次绘制 + 字体加载）
    shot = Path(args.shot)
    shot.parent.mkdir(parents=True, exist_ok=True)
    try:
        from PIL import ImageGrab

        img = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True)
        img.save(shot)
        print(f"  截图：{shot}  {img.size}")
    except Exception as exc:  # noqa: BLE001
        print(f"  [警告] 截图失败：{exc}")
    finally:
        _user32.SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0,
                             SWP_NOMOVE | SWP_NOSIZE)

    proc.terminate()
    try:
        proc.wait(timeout=10)
    except subprocess.TimeoutExpired:
        proc.kill()
    print(f"  已关闭（退出码 {proc.returncode}）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
