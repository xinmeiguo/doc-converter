"""Ctrl+C 清理（T4.5）。

这条测试必须跑**真进程**：中断是控制台事件，在 pytest 进程内模拟不出来。
做法是把 CLI 起成一个独立进程组，等它真的拉起 Word 之后再发 `CTRL_BREAK_EVENT`
（Windows 上 Ctrl+C/Ctrl+Break 是同一类事件，二者都走 `except KeyboardInterrupt`
的清理路径），然后检查两件事：**退出码 130**、**没有残留的 winword/wps**。

为什么值得单独测：中断最容易漏掉 `finally`。一旦漏掉，Word 就变成孤儿进程
锁住文件，用户下次转换会「找不到您的文件」，而且看不出是谁干的。
"""

from __future__ import annotations

import os
import shutil
import signal
import subprocess
import sys
import time
from pathlib import Path

import pytest

from conftest import GOLDEN, ROOT
from docconv.util import procs

pytestmark = pytest.mark.e2e

SRC_DOCX = GOLDEN / "case_001_notice_form" / "src.docx"

# 客户原件不随仓库分发：缺件时整模块跳过，而不是报 FileNotFoundError
if not SRC_DOCX.is_file():
    pytest.skip(f"样本未随仓库分发：{SRC_DOCX}", allow_module_level=True)


def _spawn_cli(args: list[str]) -> subprocess.Popen:
    env = dict(os.environ)
    env["PYTHONPATH"] = str(ROOT / "src")
    return subprocess.Popen(
        [sys.executable, "-m", "docconv.cli", *args],
        env=env,
        # 独立进程组：这样中断只打给它，不会顺手把 pytest 自己带走
        creationflags=subprocess.CREATE_NEW_PROCESS_GROUP,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
        text=True,
    )


def _wait_for_engine(baseline: dict, want: int, timeout: float = 90.0) -> dict:
    deadline = time.time() + timeout
    while time.time() < deadline:
        extra = procs.spawned(baseline)
        if len(extra) >= want:
            return extra
        time.sleep(0.2)
    return procs.spawned(baseline)


def test_interrupt_leaves_no_engine_process(tmp_path: Path) -> None:
    src = tmp_path / "in"
    src.mkdir()
    for i in range(12):
        shutil.copyfile(SRC_DOCX, src / f"n{i:02d}.docx")

    baseline = procs.snapshot()
    proc = _spawn_cli(
        ["batch", str(src), "-o", str(tmp_path / "out"), "--workers", "2", "--no-qc"]
    )
    try:
        started = _wait_for_engine(baseline, want=2)
        if not started:
            pytest.skip("本机没有可自动化的 Word/WPS，测不到中断清理")

        # 让它在导出中途被打断，而不是在启动阶段
        time.sleep(1.5)
        try:
            os.kill(proc.pid, signal.CTRL_BREAK_EVENT)
        except OSError as exc:  # 无控制台（GUI/CI 里跑）时无法发事件
            pytest.skip(f"无法发送控制台中断事件：{exc}")

        code = proc.wait(timeout=120)
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait(timeout=30)

    # Quit 有延迟，给它一点时间自然退出，再判定
    deadline = time.time() + 10
    while time.time() < deadline and procs.spawned(baseline):
        time.sleep(0.5)

    leftover = procs.spawned(baseline)
    assert not leftover, f"中断后仍有残留引擎进程：{leftover}"
    assert code == 130, f"中断应按 §4.4 返回 130，实际 {code}"
