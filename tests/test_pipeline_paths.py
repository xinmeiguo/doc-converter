"""调度层的失败隔离分支——批量工具最值钱的那部分。

这些路径真实批次里一定会遇到，但在单元测试里没法真去敲 Word（会慢、会脏、CI 也没有
Office）。所以用**按脚本返回结果的引擎替身**覆盖：

- 引擎一开始就起不来 → 每个文件都要有结论（且必须走 `on_result`，否则界面永远是「等待」）；
- 用户点停止（开跑前 / 跑到一半）→ 剩余记 `cancelled`，不是失败；
- 引擎在批次中途死掉（0x800706BA）→ 重建一次并**重跑同一个文件**；
- 连续两次 open 阶段失败 → 判定实例中毒，弃用重建；
- 单文件超时 / 转换异常 → 记 `convert` 失败，接着跑下一个；
- 停止回调自身抛异常 → 按「继续」处理，不能把整批带下水。
"""

from __future__ import annotations

from pathlib import Path
from typing import ClassVar

import pytest

from docconv import pipeline
from docconv.config import Config
from docconv.engines import com_word
from docconv.models import Job, JobKind, JobResult, Stage, Status

WORD = com_word.EngineInfo(
    kind="word", path="C:/Program Files/Microsoft Office/WINWORD.EXE", version="16.0", build="1"
)


def _jobs(tmp_path: Path, n: int) -> list[Job]:
    jobs = []
    for i in range(n):
        src = tmp_path / f"{i}.docx"
        src.write_bytes(b"x")
        jobs.append(
            Job(
                src=src.resolve(),
                dst=(tmp_path / "out" / f"{i}.pdf").resolve(),
                kind=JobKind.DOCX2PDF,
                rel=Path(f"{i}.docx"),
            )
        )
    return jobs


class FakeSession:
    """引擎替身：按 `script` 逐次返回结果，并记录 abort 原因。"""

    script: ClassVar[list[tuple]] = []
    instances: ClassVar[list[FakeSession]] = []
    fail_start_at: ClassVar[int] = 0  # 第 N 个实例 start() 失败（1 = 一次都起不来）

    def __init__(self, prefer: str, timeout_s: float = 120.0) -> None:
        self.info = WORD
        self.alive = True
        self.aborts: list[str] = []
        FakeSession.instances.append(self)

    # —— 生命周期 ——
    def start(self) -> com_word.EngineInfo:
        if FakeSession.fail_start_at and len(FakeSession.instances) >= FakeSession.fail_start_at:
            raise com_word.EngineError("引擎起不来（测试替身）")
        return self.info

    def healthy(self) -> bool:
        return True

    def abort(self, reason: str = "") -> None:
        self.alive = False
        self.aborts.append(reason)

    def stop(self) -> None:
        self.alive = False

    # —— 执行 ——
    def call(self, fn, *args, **kwargs):
        behavior = FakeSession.script.pop(0) if FakeSession.script else ("ok",)
        job = args[1]  # session.call(docx2pdf.convert, info, job, ...)
        tag = behavior[0]

        if tag == "ok":
            return JobResult(job=job, status=Status.OK, engine_used="word", duration_s=0.1)
        if tag == "timeout":
            raise com_word.EngineTimeout("超时（测试替身）")
        if tag == "raise":
            raise RuntimeError("转换炸了（测试替身）")
        if tag == "failed_open":
            result = JobResult(job=job, status=Status.FAILED)
            result.fail(Stage.OPEN, ValueError("文件可能已经损坏（测试替身）"))
            return result
        if tag == "failed_dead":
            result = JobResult(job=job, status=Status.FAILED)
            result.fail(Stage.OPEN, ValueError("RPC 服务器不可用（测试替身）"))
            result.error_code = 0x800706BA
            return result
        raise AssertionError(f"未知脚本指令：{tag}")


@pytest.fixture(autouse=True)
def fake_engine(monkeypatch: pytest.MonkeyPatch) -> None:
    FakeSession.script = []
    FakeSession.instances = []
    FakeSession.fail_start_at = 0
    monkeypatch.setattr(com_word, "EngineSession", FakeSession)


# ---------------------------------------------------------------- 引擎起不来
def test_engine_unavailable_reports_every_job(tmp_path: Path) -> None:
    """起不来也要一份不漏地走回调：否则报告说失败、界面全停在「等待」。"""
    FakeSession.fail_start_at = 1
    jobs = _jobs(tmp_path, 3)

    seen: list[JobResult] = []
    results = pipeline.run_to_pdf(jobs, Config(), on_result=seen.append)

    assert len(results) == 3
    assert len(seen) == 3, "引擎不可用时也必须逐条上报（P0 漏掉的那条分支）"
    assert [r.status for r in seen] == [Status.FAILED] * 3
    assert {r.reason for r in results} == {"engine_unavailable"}
    assert {r.error_stage for r in results} == {Stage.PROBE}
    assert len(FakeSession.instances) == 1


def test_empty_batch_never_starts_engine(tmp_path: Path) -> None:
    assert pipeline.run_to_pdf([], Config()) == []
    assert FakeSession.instances == []


# ---------------------------------------------------------------- 取消
def test_cancel_before_start_never_builds(tmp_path: Path) -> None:
    """用户已经不想跑了：连 Word 都不该拉起来（冷启动要 1.5–3 s）。"""
    jobs = _jobs(tmp_path, 2)
    seen: list[JobResult] = []

    results = pipeline.run_to_pdf(jobs, Config(), on_result=seen.append, should_stop=lambda: True)

    assert FakeSession.instances == []
    assert [r.reason for r in results] == ["cancelled", "cancelled"]
    assert len(seen) == 2


def test_cancel_mid_run_marks_rest_cancelled(tmp_path: Path) -> None:
    """跑到一半点停止：已完成的保留，剩余的记 cancelled（不是 failed）。"""
    jobs = _jobs(tmp_path, 3)
    stop = {"now": False}
    seen: list[JobResult] = []

    def on_result(result: JobResult) -> None:
        seen.append(result)
        stop["now"] = True  # 第一条完成即叫停

    results = pipeline.run_to_pdf(
        jobs, Config(), on_result=on_result, should_stop=lambda: stop["now"]
    )

    assert [r.status for r in results] == [Status.OK, Status.SKIPPED, Status.SKIPPED]
    assert [r.reason for r in results[1:]] == ["cancelled", "cancelled"]
    assert len(FakeSession.instances) == 1
    assert FakeSession.instances[0].alive is False, "收尾必须 stop() 掉引擎"


def test_broken_stop_callback_does_not_kill_batch(tmp_path: Path) -> None:
    def boom() -> bool:
        raise RuntimeError("停止回调自己坏了（测试替身）")

    results = pipeline.run_to_pdf(_jobs(tmp_path, 2), Config(), should_stop=boom)
    assert [r.status for r in results] == [Status.OK, Status.OK]


# ---------------------------------------------------------------- 引擎中途死掉
def test_dead_engine_retries_the_same_file(tmp_path: Path) -> None:
    """0x800706BA 是「实例没了」，不是「文件坏了」：重建后重跑同一个文件。"""
    FakeSession.script = [("failed_dead",), ("ok",)]
    results = pipeline.run_to_pdf(_jobs(tmp_path, 1), Config())

    assert len(FakeSession.instances) == 2, "应重建一次实例"
    assert results[0].status is Status.OK
    assert "retried_after_engine_restart" in results[0].warnings
    assert FakeSession.instances[0].aborts, "旧实例必须被弃用"


def test_two_open_failures_abandon_the_session(tmp_path: Path) -> None:
    """连续两次 open 阶段失败 → 实例中毒，弃用重建（坏文件本身不会触发）。"""
    FakeSession.script = [("failed_open",), ("failed_open",), ("ok",), ("ok",)]
    results = pipeline.run_to_pdf(_jobs(tmp_path, 4), Config())

    assert len(FakeSession.instances) == 2
    assert any("open 阶段连续失败" in reason for reason in FakeSession.instances[0].aborts)
    assert [r.status for r in results] == [Status.FAILED, Status.FAILED, Status.OK, Status.OK]


def test_single_open_failure_does_not_abandon(tmp_path: Path) -> None:
    """只有一次 open 失败说明是那个文件的问题，别把实例换掉（换一次要 1.5–3 s）。"""
    FakeSession.script = [("failed_open",), ("ok",)]
    results = pipeline.run_to_pdf(_jobs(tmp_path, 2), Config())

    assert len(FakeSession.instances) == 1
    assert [r.status for r in results] == [Status.FAILED, Status.OK]


# ---------------------------------------------------------------- 单文件失败
def test_timeout_aborts_session_and_continues(tmp_path: Path) -> None:
    FakeSession.script = [("timeout",), ("ok",)]
    results = pipeline.run_to_pdf(_jobs(tmp_path, 2), Config())

    assert results[0].status is Status.FAILED
    assert results[0].error_stage is Stage.CONVERT
    assert results[1].status is Status.OK, "超时只影响那一个文件"
    assert len(FakeSession.instances) == 2
    assert "单文件超时" in FakeSession.instances[0].aborts


def test_conversion_exception_is_isolated(tmp_path: Path) -> None:
    FakeSession.script = [("raise",), ("ok",)]
    results = pipeline.run_to_pdf(_jobs(tmp_path, 2), Config())

    assert results[0].status is Status.FAILED
    assert results[0].error_type == "RuntimeError"
    assert results[1].status is Status.OK


def test_engine_kind_is_reported_on_ready(tmp_path: Path) -> None:
    """G5：引擎就绪要回调一次，界面才能显示「本次使用：Word / WPS」。"""
    kinds: list[str] = []
    pipeline.run_to_pdf(_jobs(tmp_path, 1), Config(), on_engine=kinds.append)
    assert kinds == ["word"]


# ---------------------------------------------------------------- 辅助函数
def test_cancelled_is_not_a_failure(tmp_path: Path) -> None:
    job = _jobs(tmp_path, 1)[0]
    result = pipeline.cancelled(job)
    assert result.status is Status.SKIPPED
    assert result.reason == "cancelled"
    assert result.error_stage is None


def test_stopping_without_callback_is_false() -> None:
    assert pipeline._stopping(None) is False
