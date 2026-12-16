"""前端回调合同：**报告里有的，界面上必须也有**。

这里钉的是两个真实出现过的缺口（都属于「报告对、界面错」的静默不一致）：

1. 引擎重建失败时，剩余文件只进了 `results`、没走 `on_result` ——
   报告里它们是 failed，表格里却永远停在「等待」，进度条也到不了 100%；
2. `workers > 1` 时 `on_engine` 根本没被传下去 ——
   顶部一直显示「引擎：准备中…」，G5「不得静默替换引擎」在并行路径上失效。

两条都不需要真 Office：调度的可测性靠替身，真转换另有 e2e 用例。
"""

from __future__ import annotations

import queue as _queue
from pathlib import Path
from typing import ClassVar

import pytest

from docconv import pipeline, pool
from docconv.config import Config
from docconv.engines import com_word
from docconv.models import Job, JobKind, JobResult, Status


def _docx_jobs(tmp_path: Path, n: int) -> list[Job]:
    jobs = []
    for i in range(n):
        src = _touch(tmp_path / "in" / f"{i}.docx")
        jobs.append(
            Job(
                src=src,
                dst=(tmp_path / "out" / f"{i}.pdf").resolve(),
                kind=JobKind.DOCX2PDF,
                rel=Path(f"{i}.docx"),
            )
        )
    return jobs


def _touch(p: Path) -> Path:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(b"x")
    return p.resolve()


class _RebuildFailsSession:
    """第一个实例超时、重建时直接失败——最坏但一定会发生的路径。

    Word 在批次中途自行退出是实测过的（100 份并行里 2 次），
    此时若引擎又拉不起来，整批剩下的文件必须**逐个**给出结论。
    """

    built: ClassVar[list] = []

    def __init__(self, prefer: str, timeout_s: float = 120.0) -> None:
        self.info = com_word.EngineInfo(
            kind="word", path="C:/Office/WINWORD.EXE", version="16.0", build="1"
        )
        self.alive = True
        _RebuildFailsSession.built.append(self)

    def start(self) -> com_word.EngineInfo:
        if len(_RebuildFailsSession.built) > 1:
            raise com_word.EngineError("重建失败（测试替身）")
        return self.info

    def healthy(self) -> bool:
        return True

    def call(self, fn, *args, **kwargs):
        raise com_word.EngineTimeout("单文件超时（测试替身）")

    def abort(self, reason: str = "") -> None:
        self.alive = False

    def stop(self) -> None:
        self.alive = False


def test_engine_rebuild_failure_reports_every_job(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    """重建失败后，剩余任务必须逐个走 on_result，而不能只写进返回值。"""
    _RebuildFailsSession.built = []
    monkeypatch.setattr(com_word, "EngineSession", _RebuildFailsSession)
    jobs = _docx_jobs(tmp_path, 3)

    seen: list[JobResult] = []
    results = pipeline.run_to_pdf(jobs, Config(), on_result=seen.append)

    assert len(results) == 3, "返回值里每个文件都要有结局"
    assert len(seen) == 3, "回调必须一份不漏（少一份，界面上就多一行永远「等待」）"
    assert [r.status for r in seen] == [Status.FAILED] * 3
    assert [r.job for r in seen] == jobs, "顺序与计划一致，不能倒着补"


def test_worker_forwards_engine_kind(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    """子进程把「这次是谁在干」发回父进程（回调本身留在父进程，不进 pickle）。"""
    jobs = _docx_jobs(tmp_path, 1)

    def fake_run_to_pdf(shard_jobs, cfg, on_result=None, should_stop=None, on_engine=None):
        on_engine("wps")
        for job in shard_jobs:
            on_result(JobResult(job=job, status=Status.OK))

    monkeypatch.setattr(pipeline, "run_to_pdf", fake_run_to_pdf)
    out_q: _queue.Queue = _queue.Queue()

    pool._worker(JobKind.DOCX2PDF, 3, jobs, Config(), out_q)

    messages = []
    while not out_q.empty():
        messages.append(out_q.get())
    assert ("engine", 3, "wps") in messages
    assert ("done", 3, 1) in messages


def test_pipeline_forwards_on_engine_to_pool(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    """`workers > 1` 时 pipeline 必须把 on_engine 交给 pool，而不是静默丢掉。"""
    captured: dict = {}

    def fake_run_parallel(kind, jobs, cfg, on_result=None, should_stop=None, on_engine=None):
        captured["on_engine"] = on_engine
        return []

    monkeypatch.setattr(pool, "run_parallel", fake_run_parallel)
    cfg = Config()
    cfg.workers = 4

    def report(kind: str) -> None: ...

    pipeline.run(JobKind.DOCX2PDF, _docx_jobs(tmp_path, 2), cfg, on_engine=report)
    assert captured["on_engine"] is report


def test_pipeline_accepts_plain_string_kind(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    """老的探针脚本仍在传 `"docx2pdf"` 字符串：必须照旧进 DOCX→PDF 那条路。

    内部改成枚举比较（`is`）之后，字符串「不等于」任何枚举成员，所以入口处统一
    `JobKind(kind)` 收口。这条测试钉住那个收口，防止以后谁把收口删掉。
    """
    import docconv.pipeline as pl

    called: list[str] = []
    monkeypatch.setattr(pl, "run_to_pdf", lambda *a, **k: called.append("pdf") or [])
    monkeypatch.setattr(pl, "run_to_docx", lambda *a, **k: called.append("docx") or [])

    pl.run("docx2pdf", _docx_jobs(tmp_path, 1), Config())
    pl.run("pdf2docx", _docx_jobs(tmp_path, 1), Config())
    assert called == ["pdf", "docx"]
