"""DOCX → PDF 适配器（design.md §3.2）。

只做一件事：把一个 docx 导出成 PDF，并把「用了哪个引擎、多少页、有什么警告」写进 JobResult。
失败必须定位到阶段（probe / open / convert / save），不吞异常、不返回含糊的成功。
"""

from __future__ import annotations

import logging
import time
from pathlib import Path

import fitz

from ..models import Job, JobResult, Stage, Status
from ..qc import metrics as qc_metrics
from ..util import fonts, paths
from . import com_word as cw

log = logging.getLogger(__name__)


def preflight_fonts(
    app, info: cw.EngineInfo, src: Path, report_missing: bool = True
) -> list[str]:
    """转换前字体预检（ADR-010 修订）。返回警告码列表。

    只报「FontNames 里完全没有」的字体；「在册但实际未用上」由质检阶段用 PDF span 佐证。
    `info` 用于给字体列表做缓存键——1532 项逐项取一次要 0.5 s，批量里不能每个文件都付。

    `report_missing=False` 对应 `[fonts] report_missing = false`：**整段跳过**，
    连 FontNames 都不枚举（那 0.5 s 才是这个开关的主要收益）。
    """
    if not report_missing:
        return []
    declared = fonts.collect_declared_fonts(src)
    if not declared:
        return []
    try:
        available = fonts.word_font_names(
            app, cache_key=f"{info.kind}|{info.version}|{info.path}"
        )
    except Exception as exc:  # noqa: BLE001  字体枚举失败不应阻断转换
        log.warning("字体枚举失败：%s", exc)
        return ["font_check_skipped"]
    missing = fonts.missing_of(declared, available)
    return [f"missing_font: {name}" for name in missing]


def _update_fields(doc, warnings: list[str]) -> None:
    """更新域。目录页码不更新，PDF 里就是旧页码——这是 G1 的直接杀手。

    **页眉页脚是独立的 story，`Document.Fields` 不包含它们**（2026-12-09 实测：
    FAT 附录的页脚有 PAGE/NUMPAGES 两个域，`doc.Fields.Count` 仍为 1）。
    凡页眉页脚里放了 REF / SEQ / DATE 这类**非渲染期自动求值**的域，
    不做这一步就会把旧值印进 PDF。PAGE / NUMPAGES 例外——Word 在导出时
    自动重算，缓存的旧值（如 "6 of 48"）不会漏出来，实测可证。
    """
    try:
        doc.Fields.Update()
    except Exception as exc:  # noqa: BLE001  WPS 可能不支持
        log.debug("Fields.Update 失败：%s", exc)
        if "field_update_failed" not in warnings:
            warnings.append("field_update_failed")

    # 逐节逐区域更新页眉页脚域。任一项失败不阻断转换（WPS 对 Sections.Headers 支持不全）。
    try:
        for sec in doc.Sections:
            for hf in (sec.Headers, sec.Footers):
                for i in range(1, hf.Count + 1):
                    try:
                        hf.Item(i).Range.Fields.Update()
                    except Exception as exc:  # noqa: BLE001
                        log.debug("页眉页脚域更新失败（节内第 %d 个区域）：%s", i, exc)
    except Exception as exc:  # noqa: BLE001  Sections 集合不可用时不阻断
        log.debug("遍历 Sections 失败：%s", exc)

    try:
        for toc in doc.TablesOfContents:
            try:
                toc.Update()
            except Exception as exc:  # noqa: BLE001
                log.debug("TOC.Update 失败：%s", exc)
    except Exception:  # noqa: BLE001  无目录时访问集合会抛错，属正常
        pass


def _export(app, doc, dst: Path, engine_kind: str) -> None:
    if engine_kind == "wps":
        # WPS 对长参数列表支持不完整（§3.2），走精简参数；实测两参数版直接成功。
        doc.ExportAsFixedFormat(str(dst), cw.WD_EXPORT_FORMAT_PDF)
        return

    doc.ExportAsFixedFormat(
        OutputFileName=str(dst),
        ExportFormat=cw.WD_EXPORT_FORMAT_PDF,
        OpenAfterExport=False,
        OptimizeFor=cw.WD_EXPORT_OPTIMIZE_FOR_PRINT,
        Range=cw.WD_EXPORT_ALL_DOCUMENT,
        Item=cw.WD_EXPORT_DOCUMENT_CONTENT,
        IncludeDocProps=True,
        KeepIRM=True,
        CreateBookmarks=cw.WD_EXPORT_CREATE_HEADING_BOOKMARKS,
        DocStructureTags=True,
        BitmapMissingFonts=True,  # 保留，但实测不生效（ADR-010 修订）
        UseISO19005_1=False,
    )


def convert(
    app,
    info: cw.EngineInfo,
    job: Job,
    update_fields: bool = True,
    qc: bool = True,
    report_missing_fonts: bool = True,
) -> JobResult:
    """在 EngineSession 的 worker 线程里执行。异常交给上层（pipeline）判阶段。"""
    t0 = time.perf_counter()
    result = JobResult(job=job, status=Status.OK, engine_used=info.kind)
    warnings = result.warnings

    # 0) 字体预检：必须在 open 之前也能做（只读 docx 包），放最前面省一次 Word 往返的开销
    for w in preflight_fonts(app, info, job.src, report_missing_fonts):
        result.add_warning(w)

    # WPS 达不到 G1 的 99.5%（§9.9），必须显式标注，不得悄悄降低交付标准
    if info.kind == "wps":
        result.add_warning("quality_degraded: engine=wps")

    paths.ensure_parent(job.dst)

    doc = None
    try:
        # 1) open
        try:
            doc = app.Documents.Open(
                FileName=str(job.src),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
            )
        except Exception as exc:
            raise _StageError(Stage.OPEN, exc) from exc

        # 立刻验一次代理是否可用。并发/Word 状态异常时 Open 可能返回一个坏了的结果，
        # 真正的报错会推迟到 ExportAsFixedFormat 才炸，且表现为无厘头的
        # `AttributeError: Open.ExportAsFixedFormat`——那会把排查方向带偏到导出阶段。
        # 一次 `Name` 往返约 2 ms，换「失败点如实落在 open」很值。
        try:
            _ = doc.Name
        except Exception as exc:
            raise _StageError(Stage.OPEN, exc) from exc

        # 2) 域更新 + 页数
        if update_fields:
            _update_fields(doc, warnings)
        try:
            doc.Repaginate()
            result.metrics["pages_src"] = int(doc.ComputeStatistics(cw.WD_STATISTIC_PAGES))
        except Exception as exc:  # noqa: BLE001
            log.debug("页数统计失败：%s", exc)
            result.add_warning("page_count_unavailable")

        # 3) 导出
        try:
            _export(app, doc, job.dst, info.kind)
        except Exception as exc:
            raise _StageError(Stage.CONVERT, exc) from exc
    except _StageError as err:
        result.fail(err.stage, err.cause)
        result.duration_s = time.perf_counter() - t0
        return result
    finally:
        if doc is not None:
            try:
                doc.Close(False)  # 不保存：源文件只读（ADR-007）
            except Exception:  # noqa: BLE001
                log.debug("Close 失败，已忽略")

    # 4) save 校验：ExportAsFixedFormat 存在「不抛异常但没生成文件」的静默失败（§9.4）
    if not job.dst.exists() or job.dst.stat().st_size == 0:
        result.fail(Stage.SAVE, RuntimeError(f"导出后未生成有效文件：{job.dst}"))
        result.duration_s = time.perf_counter() - t0
        return result

    # 5) 页数与指标（M1 出口条件：页数必须完全一致）
    try:
        with fitz.open(job.dst) as pdf:
            result.metrics["pages_pdf"] = pdf.page_count
        if "pages_src" in result.metrics:
            same = int(result.metrics["pages_src"]) == int(result.metrics["pages_pdf"])
            result.metrics["pages_match"] = same
            if not same:
                result.add_warning("pages_mismatch")
    except Exception as exc:  # noqa: BLE001
        result.fail(Stage.QC, exc)
        result.duration_s = time.perf_counter() - t0
        return result

    # 6) §7.1 完整指标：文本相似度 + 表格形状。`--no-qc` 可跳过（抽表有开销）
    #    阈值判定（转成警告码）在 pipeline 里统一做：引擎不该知道 config 长什么样。
    if qc:
        try:
            result.metrics.update(
                qc_metrics.docx2pdf_metrics(
                    job.src, job.dst, pages_src=result.metrics.get("pages_src")
                )
            )
        except Exception as exc:  # noqa: BLE001  指标算不出来不等于文件没转成，但必须报出来
            result.add_warning("qc_failed")
            log.warning("质检指标失败（%s）：%s", job.src.name, exc)

    result.duration_s = time.perf_counter() - t0
    return result


class _StageError(Exception):
    """内部载体：把 COM 异常与其发生阶段绑在一起，避免上层猜阶段。"""

    def __init__(self, stage: Stage, cause: BaseException):
        super().__init__(f"{stage}: {cause}")
        self.stage = stage
        self.cause = cause
