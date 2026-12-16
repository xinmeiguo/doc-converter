"""T0.2-b 决定性实验：Dispatch(CLSID) 到底由哪个进程服务，且结果是否稳定。

方法：每次实例化后、Quit 前采样 winword.exe / wps.exe 的 PID 集合，
用差集判断「这次请求启动了谁」。重复 3 次验证稳定性。
"""

from __future__ import annotations

import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))

import pythoncom
import win32com.client.dynamic

from docconv.engines.com_word import WORD_CLSID, identify


def procs(name: str) -> set[int]:
    """按镜像名取 PID 集合。tasklist 是系统自带，无需额外依赖。"""
    try:
        out = subprocess.run(
            ["tasklist", "/FI", f"IMAGENAME eq {name}", "/FO", "CSV", "/NH"],
            capture_output=True, text=True, errors="ignore", timeout=15,
        ).stdout
    except Exception:  # noqa: BLE001
        return set()
    pids: set[int] = set()
    for line in out.splitlines():
        parts = line.split('","')
        if len(parts) >= 2 and parts[1].strip('"').isdigit():
            pids.add(int(parts[1].strip('"')))
    return pids


def main() -> None:
    pythoncom.CoInitialize()
    base_w = procs("winword.exe")
    base_p = procs("wps.exe")
    print(f"基线  winword={sorted(base_w)}  wps={sorted(base_p)}")
    print("-" * 70)

    for i in range(1, 4):
        app = None
        try:
            app = win32com.client.dynamic.Dispatch(WORD_CLSID)
            info = identify(app)
            time.sleep(0.8)  # 等子进程可见
            nw = procs("winword.exe") - base_w
            np_ = procs("wps.exe") - base_p
            print(
                f"第{i}次  kind={info.kind:<5} v={info.version} build={info.build}\n"
                f"        新增 winword={sorted(nw)}  新增 wps={sorted(np_)}"
            )
        except Exception as exc:  # noqa: BLE001
            print(f"第{i}次  FAILED {type(exc).__name__}: {exc}")
        finally:
            if app is not None:
                try:
                    app.Quit()
                except Exception as exc:  # noqa: BLE001
                    print(f"        Quit 警告: {exc}")
            time.sleep(0.5)

    print("-" * 70)
    print(f"结束  winword={sorted(procs('winword.exe'))}  wps={sorted(procs('wps.exe'))}")
    pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
