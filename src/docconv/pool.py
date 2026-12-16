"""多进程分片调度（design.md §4.3 / ADR-008）。

**为什么不是多线程**：COM 是 STA，一个 Word 实例只能被创建它的线程驱动；
跨线程调用必然踩到「不抛异常但没生成文件」的静默失败。所以并行只能靠进程。

**为什么不是一个文件一个任务**：每个任务都要新建 Word 实例（1.5–3 s 冷启动），
100 个文件切成 100 个任务，等于把最贵的一步重复 100 次。
因此按**分片**派发：每个 worker 一次领一组文件，内部复用同一个实例串行跑到底。

**为什么结果走 Queue 而不是等 join 收返回值**：`join()` 只能拿到最终列表，
控制台要「每完成一个立刻一行」（§4.3 print_progress）。队列是唯一能做到
既不攒到最后、又能在 worker 崩溃时保住已完成结果的方式。
"""

from __future__ import annotations

import contextlib
import logging
import multiprocessing as mp
import os
import queue as _queue
import signal
import time
from collections.abc import Callable

from .config import Config
from .models import Job, JobKind, JobResult, Stage, Status
from .util import procs

log = logging.getLogger(__name__)

# 队列轮询间隔：既要及时打印，又不能空转吃满一个核
QUEUE_POLL_S = 0.2
# worker 死掉后给队列的宽限：它可能刚 put 完结果就崩了，先收干净再判「丢失」
DEATH_GRACE_S = 1.0
# 收尾时留给 worker 自行退出的时间（超时则强杀）
JOIN_GRACE_S = 3.0


def shard(jobs: list[Job], n: int) -> list[list[Job]]:
    """轮询分配。按步长切片能让大文件和小文件混在各片里，避免「一片全是 22 页文档」。

    连续切块（jobs[i*k:(i+1)*k]）在输入按目录排序时反而容易偏斜。
    """
    return [jobs[i::n] for i in range(n)]


def _worker(kind: JobKind, wid: int, shard_jobs: list[Job], cfg: Config, out_q) -> None:
    """子进程入口。顶层函数——Windows 用 spawn，必须可 pickle。"""
    logging.basicConfig(
        level=logging.DEBUG if cfg.log_level == "debug" else logging.INFO,
        format=f"%(levelname)s W{wid} %(name)s: %(message)s",
    )
    # multiprocessing 的 spawn 会主动把 SIGINT 设成 SIG_IGN（让父进程独占 Ctrl+C 的处置权）。
    # 我们要的恰恰相反：中断时 worker 也应走 `except KeyboardInterrupt` 的清理，
    # 把自己的 Word 结束掉，而不是被 TerminateProcess 撕掉、留个孤儿给父进程兜底。
    for name in ("SIGINT", "SIGBREAK"):
        sig = getattr(signal, name, None)
        if sig is None:
            continue
        with contextlib.suppress(ValueError, OSError):  # 非主线程/无控制台
            signal.signal(sig, signal.default_int_handler)
    # 本地导入：spawn 的子进程会重新 import 整个包，放函数里能少一次顶层耦合
    from . import pipeline

    # 测试钩子：让指定 worker 在第一个文件后暴毙，用来验证「崩溃不拖垮其余分片」。
    # 只有测试会设这个变量，正常运行永远不会走到。
    crash_after = int(os.environ.get("DOCCONV_TEST_CRASH_AFTER", "0") or 0)

    sent = 0

    def emit(result: JobResult) -> None:
        nonlocal sent
        out_q.put(("result", wid, result))
        sent += 1
        if crash_after and wid == 1 and sent >= crash_after:
            log.error("W%d 按测试钩子强制退出（已完成 %d 个）", wid, sent)
            os._exit(70)  # 不走 finally：模拟真正的崩溃，不清理任何东西

    def report_engine(engine_kind: str) -> None:
        """把「这次是谁在干」回报给父进程（G5：引擎不可静默替换）。

        跨进程只能传可 pickle 的东西，所以回调本身留在父进程，子进程只发一条消息。
        """
        out_q.put(("engine", wid, str(engine_kind)))

    try:
        if kind is JobKind.DOCX2PDF:
            pipeline.run_to_pdf(shard_jobs, cfg, on_result=emit, on_engine=report_engine)
        else:
            pipeline.run_to_docx(shard_jobs, cfg, on_result=emit)
        out_q.put(("done", wid, sent))
    except BaseException as exc:  # 任何异常都要让父进程知道，不能静默死
        out_q.put(("error", wid, f"{type(exc).__name__}: {exc}"))
        raise


def _terminate(workers: list, graceful: bool = True) -> None:
    """先礼后兵：给时间自行退出（会走到 session.stop 的清理），超时才强杀。"""
    if graceful:
        deadline = time.perf_counter() + JOIN_GRACE_S
        for p in workers:
            p.join(timeout=max(0.05, deadline - time.perf_counter()))
    for p in workers:
        if p.is_alive():
            log.warning("强制结束 worker %s（pid=%s）", p.name, p.pid)
            p.terminate()
            p.join(timeout=2.0)


def run_parallel(
    kind: JobKind | str,
    jobs: list[Job],
    cfg: Config,
    on_result: Callable[[JobResult], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
    on_engine: Callable[[str], None] | None = None,
) -> list[JobResult]:
    """分片并行跑完 `jobs`，返回按输入顺序排列的结果。

    单 worker 崩溃的处理：它上报过的结果保留，没上报的文件记为
    `worker_crashed` 失败——判断依据是「该分片里还有哪些 src 没出现过」，
    而不是「进程退出码非 0」（后者会把「已经干净退出但只差一条消息」误判成崩溃）。

    `should_stop` 由前端提供。多进程下「每个文件前检查」管不到子进程，
    只能在父进程轮询时发现就终止 worker；未上报的文件记 `cancelled` 而非崩溃。
    """
    kind = JobKind(kind)  # 同 pipeline.run：对外容忍字符串，对内一律枚举
    n = max(1, min(int(cfg.workers), len(jobs)))
    shards = shard(jobs, n)
    ctx = mp.get_context("spawn")
    out_q = ctx.Queue()
    baseline = procs.snapshot()

    workers: list = []
    results: list[JobResult] = []
    reported: dict[int, set] = {i: set() for i in range(n)}
    finished: set[int] = set()
    crashed: dict[int, str] = {}
    cancelled_run = False
    engine_kinds: set[str] = set()

    def handle(msg) -> None:
        tag, wid, payload = msg
        if tag == "result":
            results.append(payload)
            reported.setdefault(wid, set()).add(payload.job.src)
            if on_result:
                on_result(payload)
        elif tag == "engine":
            # 各 worker 各报一次。相同引擎只报一次；真出现不一致（不同 worker 落到
            # 不同引擎）就合并成 "word+wps" 如实说出来，而不是让最后一次覆盖前面的。
            if payload not in engine_kinds:
                engine_kinds.add(str(payload))
                if on_engine:
                    on_engine("+".join(sorted(engine_kinds)))
        elif tag == "done":
            finished.add(wid)
            log.info("W%d 完成 %s 个文件", wid, payload)
        elif tag == "error":
            crashed[wid] = str(payload)
            finished.add(wid)
            log.error("W%d 报错退出：%s", wid, payload)
        else:  # 未知消息：说清楚，不要让队列里出现「没人认识的东西」还继续跑
            log.warning("W%s 发来未知消息类型：%r", wid, tag)

    def drain(timeout: float) -> None:
        """把队列里现有的消息全部收走（timeout 只作用于第一条）。"""
        while True:
            try:
                msg = out_q.get(timeout=timeout)
            except _queue.Empty:
                return
            handle(msg)
            timeout = 0.0

    try:
        for i, shard_jobs in enumerate(shards):
            p = ctx.Process(
                target=_worker,
                args=(kind, i, shard_jobs, cfg, out_q),
                name=f"docconv-w{i}",
            )
            p.start()
            workers.append(p)
        log.info("并行启动 %d 个进程，共 %d 个文件", n, len(jobs))

        while len(finished) < n:
            if should_stop is not None and should_stop():
                log.warning("收到停止请求：终止 %d 个 worker", len(workers))
                cancelled_run = True
                break
            try:
                handle(out_q.get(timeout=QUEUE_POLL_S))
            except _queue.Empty:
                for i, p in enumerate(workers):
                    if i in finished or p.is_alive():
                        continue
                    # 进程没了但没报 done：先把它死前发出的结果收干净再判
                    drain(DEATH_GRACE_S)
                    if i not in finished:
                        crashed[i] = f"worker 异常退出（exitcode={p.exitcode}）"
                        finished.add(i)
                        log.error("W%d 异常退出，exitcode=%s", i, p.exitcode)
    except KeyboardInterrupt:
        log.warning("用户中断：终止 %d 个 worker 并清理 COM 进程…", len(workers))
        _terminate(workers, graceful=False)
        raise
    finally:
        # 取消时也给宽限：worker 收到 SIGTERM 前若正卡在 COM 调用里，3 s 后照样强杀。
        # 但多数情况它会先跑完当前文件、走 session.stop() 自己清理，少一次孤儿兜底。
        _terminate(workers, graceful=True)
        if cancelled_run:
            # worker 死前可能刚 put 完一条结果，先收干净，别把已完成的算成已取消
            drain(DEATH_GRACE_S)
        # 全局差集清理：worker 被强杀时它自己的 Word 会变成孤儿，
        # 只能由父进程按「批处理开始前的快照」兜底收掉。
        procs.cleanup(baseline)

    if cancelled_run:
        from . import pipeline  # 局部导入：pipeline 在函数内才 import pool，顶层会成环

        for i in range(n):
            for job in shards[i]:
                if job.src in reported.get(i, set()):
                    continue
                r = pipeline.cancelled(job)
                results.append(r)
                if on_result:
                    on_result(r)
    else:
        # 崩溃分片里没上报的文件：逐个补一条失败，保证报告里每个文件都有结局
        for wid, why in crashed.items():
            for job in shards[wid]:
                if job.src in reported.get(wid, set()):
                    continue
                results.append(
                    JobResult(
                        job=job, status=Status.FAILED, engine_used=None, reason="worker_crashed"
                    ).fail(Stage.CONVERT, RuntimeError(why))
                )

    order = {job: idx for idx, job in enumerate(jobs)}
    results.sort(key=lambda r: order.get(r.job, len(order)))
    return results
