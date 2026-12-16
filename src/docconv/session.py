"""规划 → 执行 → 报告：CLI 与 GUI 共用的唯一一条路径（design.md §4）。

**为什么单独抽一层**：`--dry-run` 打印的清单、CLI 真正跑的任务、GUI 表格里列出的行，
必须是同一批对象。任何一侧自己再算一遍，迟早出现「界面说有 20 个，跑完只有 18 个」。
GUI 不做二次规划，只订阅这里产出的 `JobResult` 流。

**这一层不打印任何东西**：控制台输出留在 `cli.py`，界面刷新留在 `gui/`。
这里只负责「算出要做什么」和「做完给出结论」，两个前端各自决定怎么展示。
"""

from __future__ import annotations

import logging
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path

from .config import Config
from .models import Job, JobKind, JobResult, Status
from .util import paths as upaths

# pipeline / qc.report 故意延迟到 execute() / finalize() 内导入：
# GUI 启动时只需要 build_plan()（一个纯数据对象），却曾因为这里的顶层 import
# 把 docx(160ms) + pymupdf(105ms) + qc.metrics(180ms) 整条转换引擎栈拉进来，
# 白白多付 ~450ms。CLI 走 execute() 时照样导入，只是推迟到真正要转换的那一刻。
# 实测见 notes/m6-acceptance-2026-12-10.md。

log = logging.getLogger(__name__)


@dataclass
class Plan:
    """一次执行的全部输入：可转的 `jobs` + 不能转的 `skipped`（跳过项也要进报告）。"""

    jobs: list[Job]
    skipped: list[JobResult]

    @property
    def total(self) -> int:
        return len(self.jobs) + len(self.skipped)

    @property
    def docx_count(self) -> int:
        return sum(1 for j in self.jobs if j.kind is JobKind.DOCX2PDF)

    @property
    def pdf_count(self) -> int:
        return sum(1 for j in self.jobs if j.kind is JobKind.PDF2DOCX)

    def ordered_srcs(self) -> list[Path]:
        srcs = [j.src for j in self.jobs] + [r.job.src for r in self.skipped]
        return sorted(srcs, key=lambda p: str(p).lower())

    def only(self, kind: JobKind) -> Plan:
        """只保留某一方向的任务与跳过项。

        界面按方向启动时用它，而不是拿新的 `docx/pdf` 开关再扫一遍盘：
        一次扫描出的计划就是界面上那张表，按方向过滤后**必然**与所见一致。
        反方向的跳过项（如 `.pdf` 出现在 DOCX→PDF 这一轮）本来就不该占表，按 kind 过滤掉。
        """
        return Plan(
            jobs=[j for j in self.jobs if j.kind is kind],
            skipped=[r for r in self.skipped if r.job.kind is kind],
        )


def skip_result(s: upaths.Skip, root: Path, out_dir: Path) -> JobResult:
    """把一个「不能转」的输入变成报告里的一行。

    它是 skipped 而不是 failed：文件本身没问题，只是本工具不处理这种格式/状态。
    两条信息分开存——`reason` 给机器过滤，`error_message` 给人看怎么解决。
    """
    kind = JobKind.PDF2DOCX if s.path.suffix.lower() in upaths.PDF_SUFFIXES else JobKind.DOCX2PDF
    suffix = ".docx" if kind is JobKind.PDF2DOCX else ".pdf"
    rel = upaths.relative_of(s.path, root)
    result = JobResult(
        job=Job(src=s.path, dst=(out_dir / rel).with_suffix(suffix), kind=kind, rel=rel),
        status=Status.SKIPPED,
        reason=s.reason,
    )
    if s.hint:
        result.error_message = s.hint
    return result


def build_plan(
    srcs: list[Path],
    cfg: Config,
    *,
    docx: bool,
    pdf: bool,
    recursive: bool,
) -> Plan:
    """展开输入并算好每个文件的去处。纯计算：不建目录、不碰文件。"""
    suffixes: set[str] = set()
    near: set[str] = set()
    if docx:
        suffixes |= upaths.DOCX_SUFFIXES
        near |= upaths.NEAR_MISS
    if pdf:
        suffixes |= upaths.PDF_SUFFIXES

    files, skips = upaths.expand(
        srcs, suffixes=suffixes, recursive=recursive, exclude=[cfg.out_dir], near_miss=near
    )
    root = upaths.common_root(srcs)
    out_dir = cfg.out_dir.resolve()

    taken: set[Path] = set()  # 本批已占用的目标，防止同批重名互相覆盖
    jobs: list[Job] = []
    conflicts: list[JobResult] = []  # on_conflict = "fail" 挡下的输入，也要进报告
    fail_on_conflict = cfg.on_conflict == "fail"
    for f in files:
        is_docx = f.suffix.lower() in upaths.DOCX_SUFFIXES
        kind = JobKind.DOCX2PDF if is_docx else JobKind.PDF2DOCX
        rel = upaths.relative_of(f, root)
        dst, collided = upaths.plan_dst(
            f,
            root,
            out_dir,
            ".pdf" if is_docx else ".docx",
            flat=cfg.flat,
            taken=taken,
            fail_on_conflict=fail_on_conflict,
        )
        if collided and fail_on_conflict:
            # `on_conflict = "fail"`：重名既不覆盖也不改名。这是**策略挡下的**，
            # 不是文件有问题，所以记 skipped + `name_conflict`，并说清楚怎么解决。
            blocked = JobResult(
                job=Job(src=f, dst=dst, kind=kind, rel=rel, collision=True),
                status=Status.SKIPPED,
                reason="name_conflict",
            )
            blocked.error_message = (
                f"目标已存在：{dst}。on_conflict=fail 要求不覆盖也不改名；"
                "请换输出目录，或先处理掉同名产物"
            )
            conflicts.append(blocked)
            continue
        jobs.append(
            Job(
                src=f,
                dst=dst,
                kind=kind,
                rel=rel,
                collision=collided,
            )
        )
    return Plan(
        jobs=jobs,
        skipped=[skip_result(s, root, out_dir) for s in skips] + conflicts,
    )


def attach_lock_warnings(results: list[JobResult]) -> None:
    """报告源目录里是否留下 Office 锁文件（`~$tice_000.docx` 这种）。

    Word 以 `ReadOnly` 打开时不会建锁文件（实测单进程/2 进程各 6 份，源目录零新增），
    但**被强杀的实例**可能留下一个——超时、Ctrl+C、取消、清理孤儿都会走到那一步。
    发现就报 `stray_lock_file`，**不替用户删**：源目录里的东西只属于用户，
    工具能做的是说清楚，而不是顺手动它。
    """
    for r in results:
        if not r.ok:
            continue
        src = r.job.src
        if len(src.name) < 2:
            continue
        # Word 的 owner file 规则：把文件名前两个字符换成 `~$`，长度保持不变
        if (src.parent / ("~$" + src.name[2:])).is_file():
            r.add_warning("stray_lock_file")


def execute(
    plan: Plan,
    cfg: Config,
    on_result: Callable[[JobResult], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
    on_engine: Callable[[str], None] | None = None,
) -> list[JobResult]:
    """跑完整个计划：跳过项立刻出结论，转换项按类型分组交给调度层。

    `should_stop` 由前端提供（GUI 的「停止」按钮）。检查点是**每个文件开始前**，
    不是中途硬打断——中断一个正在导出的 Word 只会留下坏文件和孤儿进程。
    停止后剩余任务记 `skipped/cancelled`，报告里仍然是每个文件都有结局。

    `on_engine` 在 DOCX→PDF 引擎就绪（含重建）时回调一次 kind，
    界面据此显示「本次使用：Word / WPS」（purpose.md G5）。
    """
    from . import pipeline  # 延迟导入：见模块顶部说明

    results: list[JobResult] = list(plan.skipped)
    for kind in (JobKind.DOCX2PDF, JobKind.PDF2DOCX):
        group = [j for j in plan.jobs if j.kind is kind]
        if not group:
            continue
        results.extend(
            pipeline.run(
                kind,
                group,
                cfg,
                on_result=on_result,
                should_stop=should_stop,
                on_engine=on_engine,
            )
        )

    attach_lock_warnings(results)
    return results


def finalize(plan: Plan, results: list[JobResult], cfg: Config) -> tuple[Path, Path, dict]:
    """排序 → 写报告 → 汇总。排序在报告之前：并行/取消都会打乱完成顺序。"""
    from .qc import report as qc_report  # 延迟导入：见模块顶部说明

    order = {src: i for i, src in enumerate(plan.ordered_srcs())}
    results.sort(key=lambda r: order.get(r.job.src, len(order)))
    json_path, csv_path = qc_report.write_reports(results, Path(cfg.out_dir), text_min=cfg.text_min)
    return json_path, csv_path, qc_report.summarize(results, text_min=cfg.text_min)
