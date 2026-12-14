"""COM 进程卫生：快照、归属判定、清理（design.md §3.1「进程卫生」）。

原则：只清理**本工具创建**的宿主进程，绝不误杀用户自己开着的 Word / WPS。

这里用过两种判据，第二种是修正第一种之后的结论：

1. 「批处理开始后的 PID 差集」——**多进程下是错的**。worker A 的基线里没有 worker B
   稍后拉起的 Word，于是 A 收尾时把 B 正在用的 Word 杀掉，B 后续导出拿到坏代理
   （实测：100 份并行批处理里出现 `AttributeError: Open.ExportAsFixedFormat`）。
2. 「谁创建的谁负责 + 有没有可见窗口」——会话创建实例时记下**那一次**新增的 PID，
   收尾只杀自己记下的；兜底清理只杀**没有可见窗口**的（automation 起的 Word 是隐藏的，
   用户点开的有窗口）。两条合起来，才不会互相踩。
"""

from __future__ import annotations

import logging
import os

import win32api
import win32con
import win32gui
import win32process

log = logging.getLogger(__name__)

# 需要盯的宿主进程名（小写）
HOST_EXES = ("winword.exe", "wps.exe")


def snapshot() -> dict[int, str]:
    """当前 winword/wps 进程：{pid: exe 名}。

    用 EnumProcesses + 查询映像路径，约 20 ms；
    比 tasklist 子进程快一个数量级，且不依赖控制台编码。
    """
    found: dict[int, str] = {}
    for pid in win32process.EnumProcesses():
        try:
            h = win32api.OpenProcess(
                win32con.PROCESS_QUERY_LIMITED_INFORMATION | win32con.PROCESS_TERMINATE,
                False,
                pid,
            )
        except Exception:  # noqa: BLE001  系统进程无权限，正常
            continue
        try:
            path = ""
            try:
                path = win32process.GetModuleFileNameEx(h, 0)
            except Exception:  # noqa: BLE001  受保护进程会失败，退到 ImageFileName
                try:
                    path = win32process.GetProcessImageFileName(h)
                except Exception:  # noqa: BLE001
                    path = ""
            base = os.path.basename(str(path).replace("\\", "/")).lower()
            if base in HOST_EXES:
                found[int(pid)] = base
        finally:
            win32api.CloseHandle(h)
    return found


def pids_with_window() -> set[int]:
    """拥有**可见**顶层窗口的 PID —— 这就是「用户自己在用」的判据。

    automation 拉起的 Word 是隐藏的（`Visible=False`），没有可见窗口；
    用户双击打开的 Word 一定有。用它区分「能杀」和「不能杀」。
    """
    found: set[int] = set()

    def visit(hwnd, _param):  # noqa: ANN001
        try:
            if win32gui.IsWindowVisible(hwnd):
                _thread, pid = win32process.GetWindowThreadProcessId(hwnd)
                found.add(int(pid))
        except Exception:  # noqa: BLE001  窗口在枚举过程中消失
            pass
        return True

    try:
        win32gui.EnumWindows(visit, None)
    except Exception as exc:  # noqa: BLE001
        log.debug("枚举窗口失败（按全部可杀处理）：%s", exc)
    return found


def spawned(baseline: dict[int, str]) -> dict[int, str]:
    """相对基线新增的进程。**只用于兜底统计**，不要拿它直接决定杀谁（见模块注释）。"""
    now = snapshot()
    return {pid: name for pid, name in now.items() if pid not in baseline}


def terminate(pids: list[int] | set[int]) -> list[int]:
    """强制结束指定 PID，返回实际结束成功的列表。"""
    killed: list[int] = []
    for pid in pids:
        try:
            h = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, pid)
        except Exception as exc:  # noqa: BLE001  已退出或无权限
            log.debug("终止 PID %s 失败（可能已退出）：%s", pid, exc)
            continue
        try:
            win32api.TerminateProcess(h, 1)
            killed.append(pid)
        except Exception as exc:  # noqa: BLE001
            log.debug("TerminateProcess %s 失败：%s", pid, exc)
        finally:
            win32api.CloseHandle(h)
    if killed:
        log.info("已清理 COM 残留进程：%s", killed)
    return killed


def cleanup(baseline: dict[int, str]) -> list[int]:
    """兜底清理：杀掉基线之后新出现、且**没有可见窗口**的宿主进程。

    有可见窗口的一律放过——那是用户自己开的，杀了会丢他未保存的文档。
    """
    extra = spawned(baseline)
    if not extra:
        return []
    visible = pids_with_window()
    targets = [pid for pid in extra if pid not in visible]
    kept = [pid for pid in extra if pid in visible]
    if kept:
        log.warning("跳过有可见窗口的宿主进程（视为用户正在使用）：%s", kept)
    return terminate(targets)

