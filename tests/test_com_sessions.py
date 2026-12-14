"""COM 会话的并行隔离（ADR-008 修订 / T4.4）。

每个会话必须只结束**自己创建**的 Word。用「批处理开始后的 PID 差集」做判据在多进程下
是错的：worker A 的基线里没有 worker B 稍后拉起的 Word，A 收尾就把 B 的实例杀了，
B 后续导出拿到坏代理——100 份并行实测里表现为一条
`AttributeError: Open.ExportAsFixedFormat`，看起来像导出模块的 bug，其实是被断了后路。

这条测试把那个场景压成 2 个会话：停掉第一个，第二个必须还活着且还能干活。
"""

from __future__ import annotations

import time

import pytest

from conftest import GOLDEN
from docconv.engines import com_word as cw
from docconv.engines import docx2pdf
from docconv.models import Job, JobKind, Status
from docconv.util import procs

pytestmark = pytest.mark.e2e

SRC = GOLDEN / "case_001_notice_form" / "src.docx"

# 客户原件不随仓库分发：缺件时整模块跳过，而不是报 FileNotFoundError
if not SRC.is_file():
    pytest.skip(f"样本未随仓库分发：{SRC}", allow_module_level=True)


def _wait_gone(pids: set[int], timeout: float = 10.0) -> set[int]:
    """TerminateProcess 返回到进程从 EnumProcesses 消失之间有一个短暂的收尾窗口，
    立刻断言会偶发假红。"""
    deadline = time.time() + timeout
    while time.time() < deadline:
        alive = set(procs.snapshot())
        if not (pids & alive):
            return set()
        time.sleep(0.3)
    return pids & set(procs.snapshot())


def _job(tmp_path, name: str) -> Job:
    return Job(src=SRC.resolve(), dst=(tmp_path / name).resolve(), kind=JobKind.DOCX2PDF)


def test_two_sessions_own_distinct_processes(tmp_path) -> None:
    s1 = cw.EngineSession("auto", timeout_s=180)
    s2 = cw.EngineSession("auto", timeout_s=180)
    try:
        i1 = s1.start()
        i2 = s2.start()
        if i1.kind != "word" or i2.kind != "word":
            pytest.skip("本机没有可自动化的 Word（WPS 的实例语义未在此验证）")

        assert s1._owned and s2._owned, "每个会话都应记录自己拉起的宿主进程"
        assert not (s1._owned & s2._owned), f"两个会话共用了同一实例：{s1._owned} / {s2._owned}"

        # 第一个会话收尾：不能殃及第二个
        s1.stop()
        alive = set(procs.snapshot())
        assert s2._owned <= alive, f"停掉 s1 后 s2 的 Word 也被杀了：{s2._owned} vs {alive}"

        # 而且要真能用 —— 进程活着但代理坏死同样算失败
        r = s2.call(docx2pdf.convert, i2, _job(tmp_path, "after-stop.pdf"), True, False)
        assert r.status is Status.OK, f"{r.error_stage}:{r.error_type} {r.error_message}"
        assert (tmp_path / "after-stop.pdf").stat().st_size > 0
    finally:
        for s in (s1, s2):
            if s.alive:
                s.stop()


def test_single_session_cleans_up_after_itself(tmp_path) -> None:
    s = cw.EngineSession("auto", timeout_s=180)
    s.start()
    owned = set(s._owned)
    try:
        assert owned, "会话应记录自己创建的 Word"
        assert set(procs.snapshot()) >= owned
    finally:
        s.stop()

    assert not _wait_gone(owned), f"会话收尾后残留：{owned}"
