"""调度与失败隔离（design.md §4.3）。

两条调度路径：
- `--workers 1`：单进程 + 复用一个引擎实例串行（默认，省掉每文件 1.5–3 s 冷启动）。
- `--workers N`：多进程分片，见 `pool.py`（ADR-008）。

关键点：引擎重建是**惰性**的——超时/中毒先把会话弃用，等下一个任务真要跑时再建。
否则批处理最后一个文件超时，会白白多起一个 Word 实例（实测踩过）。
"""

from __future__ import annotations

import logging
from collections.abc import Callable

from .config import Config
from .engines import com_word, docx2pdf
from .engines import pdf2docx as pdf_rebuild
from .models import Job, JobKind, JobResult, Stage, Status
from .qc import metrics as qc_metrics

log = logging.getLogger(__name__)

# 连续 N 次在 open 阶段失败 → 判定实例中毒，重建一次（ADR-008 第 3 条）
POISON_STREAK = 2


def cancelled(job: Job) -> JobResult:
    """用户点了「停止」而没轮到的文件。**不是失败**——工具没做错任何事，
    只是任务被叫停；用 failed 会让报告里的失败数虚高，把人引向错误的排查方向。"""
    return JobResult(job=job, status=Status.SKIPPED, reason="cancelled")


def _stopping(should_stop: Callable[[], bool] | None) -> bool:
    if should_stop is None:
        return False
    try:
        return bool(should_stop())
    except Exception:  # 停止回调自身出错不该拖垮批处理
        log.exception("停止回调异常，按继续处理")
        return False


def _convert_once(session: com_word.EngineSession, job: Job, cfg: Config, last_kind: str | None) -> JobResult:
    """跑一个文件，把调用层异常收敛成结果。**重试不在这里做**，留给调用方判断。"""
    try:
        return session.call(
            docx2pdf.convert,
            session.info,
            job,
            cfg.update_fields,
            cfg.qc_enabled,
            cfg.font_report_missing,
        )
    except com_word.EngineTimeout as exc:
        session.abort("单文件超时")
        return JobResult(job=job, status=Status.FAILED, engine_used=last_kind).fail(Stage.CONVERT, exc)
    except BaseException as exc:  # noqa: BLE001  单文件失败绝不拖垮整批
        return JobResult(job=job, status=Status.FAILED, engine_used=last_kind).fail(Stage.CONVERT, exc)


def run_to_pdf(
    jobs: list[Job],
    cfg: Config,
    on_result: Callable[[JobResult], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
    on_engine: Callable[[str], None] | None = None,
) -> list[JobResult]:
    results: list[JobResult] = []
    if not jobs:
        return results  # 空批次不该为了「就绪」白起一个 Word 进程

    def emit(result: JobResult) -> None:
        results.append(result)
        if on_result:
            on_result(result)

    if _stopping(should_stop):
        # 连引擎都不起：用户已经不想跑了，没必要再花 3 s 拉一个 Word 出来
        for job in jobs:
            emit(cancelled(job))
        return results

    def build() -> com_word.EngineSession:
        session = com_word.EngineSession(cfg.engine_docx2pdf, timeout_s=cfg.timeout_s)
        info = session.start()
        log.info("引擎就绪：%s v%s（%s）", info.kind, info.version, info.path)
        # G5「不得静默替换引擎」的界面侧：GUI 要能把「这次到底是谁在干」显示出来，
        # 而不是只写进日志。会话重建时会再回调一次——那时可能已经从 Word 换成 WPS 了。
        if on_engine:
            on_engine(info.kind)
        return session

    try:
        session = build()
    except com_word.EngineError as exc:
        log.error("引擎不可用：%s", exc)
        # 必须经 emit 逐条上报：只 return 列表的话，报告里有失败、界面上却全是「等待」，
        # 进度条停在 0 —— 和「重建失败」那条分支是同一类不一致（P0 漏掉的一处）。
        for job in jobs:
            emit(
                JobResult(job=job, status=Status.FAILED, reason="engine_unavailable").fail(
                    Stage.PROBE, exc
                )
            )
        return results

    last_kind = session.info.kind  # 引擎已死时报告仍要能说出「上次用的是谁」（G5）
    needs_rebuild = False
    open_streak = 0

    try:
        for idx, job in enumerate(jobs):
            if _stopping(should_stop):
                log.info("收到停止请求：剩余 %d 个标记为已取消", len(jobs) - idx)
                for rest in jobs[idx:]:
                    emit(cancelled(rest))
                break

            # 每文件体检：Word 会在批次中途自行退出（实测 100 份并行里 2 次），
            # 而上一次调用还是成功的。探一下（约 2 ms）比撞 0x800706BA 便宜得多。
            if session.alive and not session.healthy():
                log.warning("引擎已失联，重建实例后继续（已完成 %d 个）", idx)
                session.abort("探针失败：实例已退出")
                needs_rebuild = True

            if needs_rebuild:
                try:
                    session = build()
                    last_kind = session.info.kind
                    needs_rebuild = False
                    open_streak = 0
                except com_word.EngineError as exc:
                    emit(JobResult(job=job, status=Status.FAILED, engine_used=last_kind,
                                   reason="engine_unavailable").fail(Stage.PROBE, exc))
                    for rest_job in jobs[idx + 1 :]:
                        # 必须走 emit 而不是 results.append：前端（GUI/控制台）只订阅
                        # on_result。直接塞进 results 会让这些行永远停在「等待」，
                        # 报告里有它们、界面上却没有结论——两边对不上正是最坏的那种不一致。
                        emit(
                            JobResult(job=rest_job, status=Status.FAILED, engine_used=last_kind,
                                      reason="engine_unavailable").fail(Stage.PROBE, exc)
                        )
                    break

            result = _convert_once(session, job, cfg, last_kind)
            if not session.alive:  # 超时/异常里已经 abort 过，下个文件前必须重建
                needs_rebuild = True
            # 引擎在转换中途死掉：重建一次并**重跑同一个文件**。
            # 判据只看 hresult（`is_engine_dead`），不看阶段——`Documents.Open` 撞到
            # 0x800706BA 同样是「实例没了」，而坏文件在 open 阶段报的是
            # 「文件可能已经损坏」，hresult 不同，不会被误判成引擎问题。
            elif result.status is Status.FAILED and com_word.is_engine_dead(result.error_code):
                log.warning("引擎在 %s 阶段失联（0x%08X），重建后重试：%s",
                            result.error_stage, result.error_code or 0, job.display)
                session.abort("转换中途失联")
                needs_rebuild = True
                try:
                    session = build()
                    last_kind = session.info.kind
                    needs_rebuild = False
                    open_streak = 0
                    result = _convert_once(session, job, cfg, last_kind)
                    result.add_warning("retried_after_engine_restart")
                except com_word.EngineError as exc:
                    result.fail(Stage.CONVERT, exc)

            _apply_verdict(result, JobKind.DOCX2PDF, cfg)
            emit(result)

            # 中毒检测：open 阶段连续失败说明实例状态已坏，重建才能继续
            if result.error_stage is Stage.OPEN:
                open_streak += 1
                if open_streak >= POISON_STREAK and result.status is Status.FAILED:
                    log.warning("连续 %d 次 open 失败，弃用当前实例", open_streak)
                    session.abort("open 阶段连续失败")
                    needs_rebuild = True
            else:
                open_streak = 0
    except KeyboardInterrupt:
        log.warning("用户中断，正在清理引擎与进程…")
        session.abort("KeyboardInterrupt")
        raise
    finally:
        if session.alive:
            session.stop()

    return results


def run_to_docx(
    jobs: list[Job],
    cfg: Config,
    on_result: Callable[[JobResult], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[JobResult]:
    """PDF→DOCX 串行调度。

    与 run_to_pdf 的差别不只是"没有 COM"：这条线没有共享的可中毒状态，
    每个文件完全独立，所以不需要会话、不需要重建、不需要 open 连续失败检测。
    失败隔离只做一件事：单文件异常收敛成 failed 结果，接着跑下一个。
    """
    results: list[JobResult] = []
    for idx, job in enumerate(jobs):
        if _stopping(should_stop):
            log.info("收到停止请求：剩余 %d 个标记为已取消", len(jobs) - idx)
            for rest in jobs[idx:]:
                results.append(cancelled(rest))
                if on_result:
                    on_result(results[-1])
            break
        try:
            result = pdf_rebuild.convert(
                job,
                cfg.engine_pdf2docx,
                verify=cfg.qc_enabled,
                border_tolerance=cfg.pdf2docx_border_tolerance,
            )
        except Exception as exc:  # 单文件失败不拖垮整批
            log.exception("PDF→DOCX 失败：%s", job.src.name)
            result = JobResult(
                job=job, status=Status.FAILED, engine_used=cfg.engine_pdf2docx
            ).fail(Stage.CONVERT, exc)
        _apply_verdict(result, JobKind.PDF2DOCX, cfg)
        results.append(result)
        if on_result:
            on_result(result)
    return results


def run(
    kind: JobKind | str,
    jobs: list[Job],
    cfg: Config,
    on_result: Callable[[JobResult], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
    on_engine: Callable[[str], None] | None = None,
) -> list[JobResult]:
    """按 `cfg.workers` 选调度路径。

    分片并行只在「文件数 ≥ 进程数」时才划算：N 个文件切成 4 片，每片仍要付一次冷启动，
    30 s 的文档摊到 4 个 Word 上反而更慢。故 `n = min(workers, len(jobs))`。
    """
    # 允许传字符串：老的探针脚本与外部调用还在用 "docx2pdf" 这种写法。
    # 内部一律按枚举比较（`is`），避免拼写错误悄悄走到另一条分支。
    kind = JobKind(kind)
    if not jobs:
        return []
    if cfg.workers <= 1 or len(jobs) == 1:
        if kind is JobKind.DOCX2PDF:
            return run_to_pdf(jobs, cfg, on_result, should_stop, on_engine)
        return run_to_docx(jobs, cfg, on_result, should_stop)

    from . import pool

    return pool.run_parallel(kind, jobs, cfg, on_result, should_stop, on_engine)


def _apply_verdict(result: JobResult, kind: JobKind, cfg: Config) -> None:
    """把指标翻译成警告码。**阈值判定只在这里做一次**，引擎与 qc 都不重复。

    失败的/跳过的结果没有完整指标，也无需判定；`--no-qc` 时同样跳过。
    命名冲突不是质检项（关掉 `--no-qc` 也该报），所以放在前面的独立分支。
    """
    if result.ok and result.job.collision:
        result.add_warning("name_collision")
    if not cfg.qc_enabled or result.status is not Status.OK:
        return
    for warn in qc_metrics.evaluate(kind, result.metrics, cfg):
        result.add_warning(warn)
