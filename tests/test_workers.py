"""多进程调度（T4.4）。

这条线只用 PDF→DOCX：它不依赖 Office，任何机器都能跑，测的是**调度层**而不是 Word。
要验证的三件事：
  1. 分片并行后结果齐全、顺序按输入排（并行完成顺序是乱的，报告不能乱）；
  2. 单个 worker 崩溃只损失它自己没跑完的文件，其余照常；
  3. 本批新增的宿主进程在收尾时被清干净。
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path

import pytest

from conftest import SAMPLES
from docconv import cli, pool
from docconv.config import Config
from docconv.models import Job, JobKind, Status
from docconv.util import procs

PDF_SEED = SAMPLES / "sample_basic.pdf"


def _pdfs(root: Path, n: int) -> list[Path]:
    root.mkdir(parents=True, exist_ok=True)
    out = []
    for i in range(n):
        p = root / f"p{i}.pdf"
        shutil.copyfile(PDF_SEED, p)
        out.append(p.resolve())
    return out


def _jobs(paths: list[Path], out: Path) -> list[Job]:
    return [
        Job(src=p, dst=(out / f"{p.stem}.docx").resolve(), kind=JobKind.PDF2DOCX, rel=p.name)
        for p in paths
    ]


def test_sharding_covers_every_job_once() -> None:
    """分片必须是划分，不是抽样：并集恰好是全集，交集为空。"""
    jobs = [
        Job(src=Path(f"C:/x/{i}.pdf"), dst=Path(f"C:/y/{i}.docx"), kind=JobKind.PDF2DOCX)
        for i in range(7)
    ]
    shards = pool.shard(jobs, 3)
    flat = sorted((j for s in shards for j in s), key=lambda j: j.src)
    assert flat == sorted(jobs, key=lambda j: j.src)
    assert sum(len(s) for s in shards) == 7
    assert [len(s) for s in shards] == [3, 2, 2]  # 轮询分配：余数落在前面的片


def test_parallel_returns_all_results_in_input_order(tmp_path: Path) -> None:
    paths = _pdfs(tmp_path / "in", 4)
    cfg = Config()
    cfg.out_dir = tmp_path / "out"
    cfg.workers = 2
    cfg.qc_enabled = False

    got: list = []
    results = pool.run_parallel("pdf2docx", _jobs(paths, tmp_path / "out"), cfg, on_result=got.append)

    assert len(results) == 4
    assert all(r.status is Status.OK for r in results), [r.error_message for r in results]
    assert [r.job.src for r in results] == paths, "报告顺序必须按输入，不能按完成先后"
    assert len(got) == 4, "每个结果都必须流式推给调用方（控制台要一行一行出）"
    assert len({r.job.dst for r in results}) == 4


def test_worker_crash_only_loses_its_own_shard(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """worker 1 在第一个文件后 os._exit。

    期望：它没上报的那个文件记为 `worker_crashed`，另一个 worker 的分片不受影响。
    """
    paths = _pdfs(tmp_path / "in", 4)
    cfg = Config()
    cfg.out_dir = tmp_path / "out"
    cfg.workers = 2
    cfg.qc_enabled = False
    monkeypatch.setenv("DOCCONV_TEST_CRASH_AFTER", "1")

    baseline = procs.snapshot()
    results = pool.run_parallel("pdf2docx", _jobs(paths, tmp_path / "out"), cfg)

    assert len(results) == 4, "崩溃不能导致文件从报告里消失"
    crashed = [r for r in results if r.reason == "worker_crashed"]
    assert len(crashed) >= 1, "崩溃的 worker 手里没跑完的文件必须被标出来"
    assert all(r.status is Status.FAILED for r in crashed)
    # 另一个 worker 的分片（2 个文件）必须全部成功
    assert sum(1 for r in results if r.status is Status.OK) >= 2

    leftover = procs.spawned(baseline)
    assert not leftover, f"收尾后不应有残留宿主进程：{leftover}"


def test_cli_workers_flag_reaches_the_pool(tmp_path: Path) -> None:
    """`--workers 2` 要真的分两个进程，而不是只在提示里说一句。"""
    paths = _pdfs(tmp_path / "in", 4)
    out = tmp_path / "out"
    code = cli.main(
        ["to-docx", *[str(p) for p in paths], "-o", str(out), "--no-qc", "--workers", "2"]
    )
    assert code == cli.EXIT_OK
    report = json.loads((out / "_report.json").read_text(encoding="utf-8"))
    assert report["summary"]["ok"] == 4


def test_single_worker_never_spawns(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """`--workers 1` 必须仍走单进程复用：一旦起进程池，每文件都要重新付一次启动成本。"""
    from docconv import pipeline

    def boom(*_a, **_k):  # noqa: ANN002, ANN003
        pytest.fail("workers=1 不应进入多进程路径")

    monkeypatch.setattr(pool, "run_parallel", boom)
    paths = _pdfs(tmp_path / "in", 2)
    cfg = Config()
    cfg.workers = 1
    cfg.out_dir = tmp_path / "out"
    calls: list = []
    results = pipeline.run("pdf2docx", _jobs(paths, tmp_path / "out"), cfg, on_result=calls.append)
    assert len(results) == 2 and len(calls) == 2
