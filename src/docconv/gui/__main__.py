"""GUI 进程入口（`pythonw.exe -m docconv.gui` 走到这里）。

**为什么这里要自己兜异常**：`pythonw.exe` 没有控制台，`sys.stderr` 是 `None`。
任何未捕获异常（最常见的是 PySide6 缺失或 DLL 加载失败）都会让进程静默退出，
用户看到的现象是「双击了，没反应」——没有任何线索可查。

所以这里做两件事：
1. 把完整 traceback 写进 `%LOCALAPPDATA%\\docconv\\startup-error.log`；
2. 用 Win32 `MessageBoxW` 弹一个能看懂的窗口（**不用 Qt**：Qt 本身可能就是失败原因）。

正常路径下这段代码不会执行，也不拖慢启动。
"""

from __future__ import annotations

import os
import sys
import time
import traceback
from pathlib import Path


def _log_dir() -> Path:
    folder = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "docconv"
    try:
        folder.mkdir(parents=True, exist_ok=True)
    except OSError:
        folder = Path.home()
    return folder


def _report(exc_text: str) -> Path:
    folder = _log_dir()
    path = folder / "startup-error.log"
    try:
        with path.open("a", encoding="utf-8") as fh:
            fh.write(f"\n===== {time.strftime('%Y-%m-%d %H:%M:%S')} =====\n")
            fh.write(exc_text)
    except OSError:
        path = Path("（日志无法写入）")

    last = exc_text.strip().splitlines()[-1] if exc_text.strip() else "未知错误"
    msg = (
        f"docconv 界面启动失败。\n\n{last}\n\n"
        f"完整信息已写入：\n{path}\n\n"
        "常见原因：目录不完整（缺少 runtime 或 lib）。\n"
        "请重新解压完整的 docconv 压缩包后再试。"
    )
    try:
        import ctypes

        ctypes.windll.user32.MessageBoxW(None, msg, "docconv", 0x10)  # MB_ICONERROR
    except Exception:  # noqa: BLE001  连弹窗都失败就只能认了，日志已经落下
        pass
    return path


def main() -> int:
    try:
        from . import run

        return run()
    except SystemExit:
        raise
    except BaseException:  # noqa: BLE001  进程边界：这里必须兜住一切
        _report(traceback.format_exc())
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
