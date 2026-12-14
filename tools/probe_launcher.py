"""测轻量启动器 exe 的「双击到窗口出现」耗时。

启动器是 GUI 子系统的原生 exe，真正开窗口的是它拉起的 pythonw.exe 子进程，
所以不能像 probe_dist_gui.py 那样按启动进程 PID 找窗口——必须按窗口标题找。

    python tools/probe_launcher.py --exe dist/docconv/docconv.exe
"""

from __future__ import annotations

import argparse
import ctypes
import os
import subprocess
import sys
import time
from ctypes import wintypes
from pathlib import Path

_user32 = ctypes.windll.user32
WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)


def docconv_windows() -> list[tuple[int, int, int, int, int, int, str]]:
    found: list[tuple[int, int, int, int, int, int, str]] = []

    def cb(hwnd, _):  # noqa: ANN001
        if not _user32.IsWindowVisible(hwnd):
            return True
        n = _user32.GetWindowTextLengthW(hwnd)
        if n < 2:
            return True
        buf = ctypes.create_unicode_buffer(n + 1)
        _user32.GetWindowTextW(hwnd, buf, n + 1)
        title = buf.value
        if "docconv" not in title.lower() or "资源管理器" in title:
            return True
        rect = wintypes.RECT()
        _user32.GetWindowRect(hwnd, ctypes.byref(rect))
        pid = wintypes.DWORD()
        _user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        found.append((hwnd, pid.value, rect.left, rect.top, rect.right, rect.bottom, title))
        return True

    _user32.EnumWindows(WNDENUMPROC(cb), 0)
    return found


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--exe", default=str(Path(__file__).resolve().parents[1] / "dist/docconv/docconv.exe"))
    ap.add_argument("--timeout", type=float, default=18.0)
    ap.add_argument("--runs", type=int, default=3)
    ap.add_argument("--shot", default="")
    args = ap.parse_args()

    exe = Path(args.exe).resolve()
    if not exe.is_file():
        raise SystemExit(f"找不到 {exe}")
    env = {
        "SystemRoot": r"C:\Windows",
        "WINDIR": r"C:\Windows",
        "PATH": r"C:\Windows\system32;C:\Windows",
        "TEMP": str(Path.home() / "AppData/Local/Temp"),
        "TMP": str(Path.home() / "AppData/Local/Temp"),
        "USERPROFILE": str(Path.home()),
        "LOCALAPPDATA": str(Path.home() / "AppData/Local"),
        "APPDATA": str(Path.home() / "AppData/Roaming"),
    }
    before = {w[1] for w in docconv_windows()}
    times: list[float] = []

    for i in range(args.runs):
        t0 = time.perf_counter()
        proc = subprocess.Popen(
            [str(exe)], cwd=str(exe.parent), env=env,
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        win = None
        while time.perf_counter() - t0 < args.timeout:
            if proc.poll() is not None:
                print(f"  第 {i+1} 次：启动器提前退出 code={proc.returncode}")
                break
            for w in docconv_windows():
                if w[1] not in before:
                    win = w
                    break
            if win:
                break
            time.sleep(0.03)
        dt = time.perf_counter() - t0
        if win is None:
            print(f"  第 {i+1} 次：{args.timeout}s 内无窗口")
            proc.terminate()
            return 3
        times.append(dt)
        print(f"  第 {i+1} 次：窗口出现 {dt:.2f}s  pid={win[1]}  hwnd=0x{win[0]:X}")

        if args.shot and i == 0:
            hwnd, _, left, top, right, bottom, _ = win
            TOPMOST, NOTOPMOST = -1, -2
            FLAGS = 0x0002 | 0x0004 | 0x0040
            _user32.SetWindowPos(hwnd, TOPMOST, 0, 0, 0, 0, FLAGS)
            _user32.SetForegroundWindow(hwnd)
            time.sleep(1.0)
            from PIL import ImageGrab

            shot = Path(args.shot)
            shot.parent.mkdir(parents=True, exist_ok=True)
            ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True).save(shot)
            print(f"    截图：{shot}")
            _user32.SetWindowPos(hwnd, NOTOPMOST, 0, 0, 0, 0, FLAGS)

        before.add(win[1])
        # 用 WM_CLOSE 优雅关窗：taskkill /T 会连带杀掉同进程树里的启动器，
        # 下一轮探针就可能把上一轮残留的窗口/进程当成新窗口（实测 15.9 s 假数据）。
        _user32.PostMessageW(win[0], 0x0010, 0, 0)  # WM_CLOSE
        time.sleep(0.8)
        # 兜底：仅当窗口还在时按 PID 强杀，绝不用 /T
        if any(w[0] == win[0] for w in docconv_windows()):
            subprocess.run(
                ["taskkill", "/PID", str(win[1]), "/F"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
            time.sleep(0.4)

    if times:
        print(f"\n中位 {sorted(times)[len(times)//2]:.2f}s  （{', '.join(f'{t:.2f}' for t in times)}）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
