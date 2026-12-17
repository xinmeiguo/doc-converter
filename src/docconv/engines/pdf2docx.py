"""PDF→DOCX 适配器（design.md §3.3，ADR-005 / ADR-006）。

与 docx2pdf 的结构性差异：这条线**不依赖 Office**，纯库内重建版面，
因此没有 COM 生命周期、没有实例中毒、不需要 STA 线程。
代价是它做的是「逆向重建」——PDF 里没有「表格」这个对象，只有线和文字坐标，
所以表格是几何推断出来的，保真天花板低于 DOCX→PDF（ADR-004）。

流程固定为：探针 → 跳过判定 → 引擎转换 → 产物核对。
探针必须在引擎之前，否则加密/扫描件会让引擎抛一堆无意义的内部异常。
"""

from __future__ import annotations

import logging
import time
from dataclasses import dataclass
from pathlib import Path

import fitz  # PyMuPDF

from ..models import Job, JobResult, Stage, Status
from ..qc import metrics as qc_metrics

log = logging.getLogger(__name__)

ENGINE_PDF2DOCX = "pdf2docx"
ENGINE_DOCLING = "docling"
ENGINES = (ENGINE_PDF2DOCX, ENGINE_DOCLING)

# ADR-006 扫描件判据：全文有效字符少 + 图片铺满页面
SCAN_TEXT_MIN = 20
SCAN_IMAGE_RATIO = 0.70

# 表格边框连接容差（pdf2docx 默认 0.5）。**这是实测调出来的，不是猜的**：
# 0.5 时行与行之间的横线只要断开 0.5pt 以上就被判成两张表 → 大表被切成一片单行碎片。
# 2026-12-09 在 22 页 FAT 附录上实测：
#   默认 0.5 → 92 张表，其中 52 张只有 1 行
#   1.0     → 77 张表，其中 40 张单行，且源文档的 22 张表全部还原为完整大表
# 简单表格上无副作用（13×6 表单、3 张 5×4 表，两种参数结果完全一致）。
# 阈值 ≥1.0 后结果饱和，故取 1.0 而不取更激进的值——多合并的风险比少合并更难排查。
BORDER_TOLERANCE_DEFAULT = 1.0


@dataclass
class PdfProbe:
    """打开 PDF 后立刻可知的事实，用于跳过判定与报告。"""

    pages: int = 0
    text_chars: int = 0
    image_ratio: float = 0.0
    encrypted: bool = False
    needs_password: bool = False
    restricted: bool = False
    page_width_pt: float = 0.0
    page_height_pt: float = 0.0

    @property
    def is_scanned(self) -> bool:
        return self.text_chars < SCAN_TEXT_MIN and self.image_ratio > SCAN_IMAGE_RATIO


def probe(src: Path) -> PdfProbe:
    """只读探测，不改文件。

    加密分两种，结论完全不同（2026-12-09 实测，PyMuPDF 1.27）：
    - **需要打开密码**：`needs_pass=1`、`authenticate("")=0`，文字读不到 → 必须跳过。
    - **仅有权限密码**（禁复制/禁打印，厂商 PDF 常见）：`needs_pass=0`、能读文字，
      但 `permissions` 的 PRINT/COPY 位为 0 → 可以转，但要记 warning。

    **不能用 `is_encrypted` 判权限限制**：仅权限密码的样本实测 `is_encrypted=False`，
    按它判断会全部漏掉。未加密文档的 `permissions` 是负数（-4），不是 -1，
    也不能用 `permissions != -1` 判断，必须逐位查。
    """
    info = PdfProbe()
    doc = fitz.open(str(src))
    try:
        # 页数在加密状态下也能读：先拿事实，再决定跳不跳。
        # （此前这条赋值放在加密判断之后，导致「需密码」的文件在报告里页数是 0。）
        info.pages = doc.page_count
        if doc.needs_pass:
            info.encrypted = True
            if doc.authenticate("") <= 0:
                info.needs_password = True
                return info

        perm = doc.permissions
        info.restricted = not (perm & fitz.PDF_PERM_PRINT) or not (perm & fitz.PDF_PERM_COPY)
        chars = 0
        ratios: list[float] = []
        for idx, page in enumerate(doc):
            chars += len("".join(page.get_text("text").split()))
            if idx == 0:
                info.page_width_pt = round(page.rect.width, 2)
                info.page_height_pt = round(page.rect.height, 2)
            area = page.rect.width * page.rect.height
            if area > 0:
                covered = 0.0
                for img in page.get_images(full=True):
                    try:
                        for rect in page.get_image_rects(img[0]):
                            covered += rect.width * rect.height
                    except Exception:  # noqa: BLE001  单张图取不到位置不影响整体判定
                        continue
                ratios.append(min(covered / area, 1.0))
        info.text_chars = chars
        info.image_ratio = round(sum(ratios) / len(ratios), 4) if ratios else 0.0
        return info
    finally:
        doc.close()


def convert(
    job: Job,
    engine: str = ENGINE_PDF2DOCX,
    verify: bool = True,
    border_tolerance: float = BORDER_TOLERANCE_DEFAULT,
) -> JobResult:
    """单文件 PDF→DOCX。返回 JobResult，不抛业务异常（库异常都收敛成 failed）。

    verify=False 跳过产物核对——它要逐页抽表（PyMuPDF find_tables），几十页的 PDF 上要花时间，
    批量时这是纯开销；`--no-qc` 就落到这个开关上。
    """
    t0 = time.perf_counter()
    result = JobResult(job=job, status=Status.OK, engine_used=engine)

    def done() -> JobResult:
        result.duration_s = round(time.perf_counter() - t0, 3)
        return result

    # ---- 1) 探针
    try:
        info = probe(job.src)
    except Exception as exc:  # noqa: BLE001  打不开就是 probe 阶段失败，不必猜原因
        return done().fail(Stage.PROBE, exc)

    result.metrics.update(
        pages_pdf=info.pages,
        page_w_pt=info.page_width_pt,
        page_h_pt=info.page_height_pt,
        text_chars_src=info.text_chars,
        image_ratio=info.image_ratio,
    )
    if info.needs_password:
        result.status = Status.SKIPPED
        result.reason = "password_protected"
        return done()

    if info.restricted:
        # 只有权限限制（禁打印/禁复制）：转出来可用，但必须让使用者知道源文件声明了限制
        result.add_warning("pdf_permission_restricted")

    if info.is_scanned:
        result.status = Status.SKIPPED
        result.reason = "no_text_layer"
        return done()

    if info.pages == 0:
        result.status = Status.SKIPPED
        result.reason = "empty_pdf"
        return done()

    # ---- 2) 引擎
    try:
        _run_engine(engine, job.src, job.dst, border_tolerance)
    except Exception as exc:  # noqa: BLE001
        result.engine_used = engine
        return done().fail(Stage.CONVERT, exc)

    # 库不抛异常但没产出文件，是最难查的一种失败（静默失败）。必须显式拦。
    if not job.dst.is_file() or job.dst.stat().st_size == 0:
        result.engine_used = engine
        return done().fail(
            Stage.SAVE, RuntimeError(f"引擎返回成功但未生成有效输出：{job.dst}")
        )

    # ---- 3) 产物修正：固定行高改成最小值 + 页眉页脚距离压缩
    try:
        relaxed = relax_row_heights(job.dst)
        if relaxed:
            result.metrics["rows_relaxed"] = relaxed
    except Exception as exc:  # noqa: BLE001  修正失败不应让整份产物作废
        log.debug("行高修正失败：%s", exc)
        result.add_warning("row_height_patch_failed")

    try:
        sections = normalize_section_margins(job.dst)
        if sections:
            result.metrics["sections_margin_fixed"] = sections
    except Exception as exc:  # noqa: BLE001
        log.debug("页眉页脚距离修正失败：%s", exc)
        result.add_warning("margin_patch_failed")

    if not verify:
        result.metrics["size_dst"] = job.dst.stat().st_size
        return done()

    # ---- 4) 产物核对（§7.2 口径，与 M3 共用一套实现，不在这里另造）
    try:
        result.metrics.update(qc_metrics.pdf2docx_metrics(job.src, job.dst))
    except Exception as exc:  # noqa: BLE001
        # 产物已存在但读不了 —— 交给报告，不删除它（用户可能要人工查看）
        result.add_warning("output_unreadable")
        return done().fail(Stage.QC, exc)

    return done()


# ---------------------------------------------------------------- 引擎实现
def _run_engine(engine: str, src: Path, dst: Path, border_tolerance: float) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    if engine == ENGINE_PDF2DOCX:
        _run_pdf2docx(src, dst, border_tolerance)
    elif engine == ENGINE_DOCLING:
        _run_docling(src, dst)
    else:
        raise ValueError(f"未知 PDF→DOCX 引擎：{engine}（可选 {' | '.join(ENGINES)}）")


def _run_pdf2docx(src: Path, dst: Path, border_tolerance: float) -> None:
    from pdf2docx import Converter

    # pdf2docx 不走自己的 logger，直接 logging.info() 打到 root，
    # 会把 "Start to convert / [1/4] Opening document..." 全灌进控制台，
    # 让批量输出的表格彻底没法看。转换期间临时抬高 root 级别压掉它。
    # 只压 INFO：`-v` 开 DEBUG 时保留原始输出，否则排查问题时反而没有线索。
    root = logging.getLogger()
    prev = root.level
    if prev > logging.DEBUG:
        root.setLevel(logging.WARNING)
    try:
        cv = Converter(str(src))
        try:
            # multi_processing=True 在小文件上更慢且偶发崩溃（design.md §3.3）
            cv.convert(
                str(dst),
                start=0,
                end=None,
                multi_processing=False,
                connected_border_tolerance=border_tolerance,
            )
        finally:
            cv.close()
    finally:
        root.setLevel(prev)


def _run_docling(src: Path, dst: Path) -> None:
    """docling 分支。**依赖未装时必须给出安装提示，不能只管崩。**

    注意：`save_as_docx` 的签名按 docling 官方文档写，本机未装 docling（约 2GB），
    T2.4 只验证了「未装时提示清晰」，实际转换路径**未经实测**。
    """
    try:
        from docling.document_converter import DocumentConverter
    except ImportError as exc:
        raise RuntimeError(
            "engine=docling 未安装。安装：pip install docling（含 torch，约 2GB）。"
            "默认引擎 pdf2docx 不需要该依赖。"
        ) from exc

    conv = DocumentConverter()
    res = conv.convert(str(src))
    doc = getattr(res, "document", res)
    doc.save_as_docx(path=str(dst))


# ---------------------------------------------------------------- 产物修正
# 页眉/页脚距离。Word 默认 1.27cm，pdf2docx 不设置，于是正文被这块空白带向下推。
# 实测（2026-12-09，22 页 FAT 附录，每页内容几乎顶满，页眉页脚均为空）：
#   hdr/ftr=1.27cm（默认）→ 回转 docx 再导出 **44 页**（源 22 页，翻倍）
#   0.50cm → 44 页 ｜ 0.40cm → 29 页 ｜ 0.20cm → 27 页 ｜ 0.10cm → 24 页 ｜ 0.00cm → 24 页
# 机理：Word 的正文起点是 max(top_margin, header_distance + 页眉高)。pdf2docx 生成的
# 页眉是**空段落**，但空段落自带行高，于是 1.27+0.6cm 把正文推到了 1.87cm，而
# top_margin 只有 0.75cm——每页白扔 1.1cm。这份文档每页都顶满，余量不足 2pt，
# 页脚那块（约 1cm）整块被推到下一页 → **每节翻一页**，22 页变 44 页。
# 设 0 后正文完全由 top_margin 决定，不再有额外空白带；0 与 0.1cm 结果相同，
# 说明已到下限，故取 0。页眉为空，不存在把内容裁到不可打印区的问题。
HEADER_FOOTER_DISTANCE_CM = 0.0


def normalize_section_margins(docx_path: Path) -> int:
    """把页眉/页脚距离压到 `HEADER_FOOTER_DISTANCE_CM`，返回改动的节数。

    只动页眉页脚距离，**不动 top/bottom/left/right 页边距**——页边距是 pdf2docx
    从 PDF 内容边界量出来的，改了会真的改变版面比例；页眉页脚距离只影响那块空白带。
    """
    from docx import Document
    from docx.shared import Cm

    d = Document(str(docx_path))
    changed = 0
    for sec in d.sections:
        try:
            same = (
                sec.header_distance is not None
                and abs(sec.header_distance.cm - HEADER_FOOTER_DISTANCE_CM) < 0.01
                and sec.footer_distance is not None
                and abs(sec.footer_distance.cm - HEADER_FOOTER_DISTANCE_CM) < 0.01
            )
        except (TypeError, AttributeError):
            same = False
        if not same:
            sec.header_distance = Cm(HEADER_FOOTER_DISTANCE_CM)
            sec.footer_distance = Cm(HEADER_FOOTER_DISTANCE_CM)
            changed += 1
    if changed:
        d.save(str(docx_path))
    return changed


def relax_row_heights(docx_path: Path) -> int:
    """把表格行的固定行高（EXACTLY）改成最小值（AT_LEAST），返回改动行数。

    **这是实测出来的必修项，不是洁癖。** pdf2docx 用 PDF 里量到的行高写成 EXACTLY
    （固定值）。后果：使用者打开 docx 往里加一个字，超出固定高度的内容**直接被裁掉**，
    连 Word 自己导出 PDF 时都不报错、不提示。

    2026-12-09 复现：13×6 表单的第 5 行固定 23.9pt，单元格里追加一句话后导出 PDF，
    追加内容只显示前 6 个字，后半句"验证行高是否会把内容裁掉"整段消失。

    AT_LEAST 的语义是「至少这么高」，不加内容时版式完全不变（高度不会缩），
    加了内容才自动撑开。所以改这个不会破坏已有排版。
    """
    from docx import Document
    from docx.enum.table import WD_ROW_HEIGHT_RULE

    d = Document(str(docx_path))
    changed = 0
    for table in d.tables:
        for row in table.rows:
            if row.height_rule == WD_ROW_HEIGHT_RULE.EXACTLY:
                row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                changed += 1
    if changed:
        d.save(str(docx_path))
    return changed
