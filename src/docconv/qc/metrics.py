"""质检指标（design.md §7.1 / §7.2）。

两条线用两套标尺（ADR-004）：
  - DOCX→PDF 是**渲染型**：同一 Word 引擎，可以要求页数严格相等、文本几乎逐字符相同。
  - PDF→DOCX 是**重建型**：PDF 里没有「表格」对象，表格是几何推断出来的，
    顺序会变、位置会偏。合格判定看 `lost_chars == 0`，不看序列相似度、不看像素。

字段名与 §7.1 / §7.2 一致，报告层只读这里产出的 dict。
"""

from __future__ import annotations

import logging
from dataclasses import dataclass
from pathlib import Path

import fitz  # PyMuPDF
from docx import Document
from docx.oxml.ns import qn

from ..config import Config
from ..models import JobKind
from . import text as qtext

log = logging.getLogger(__name__)

# PyMuPDF 的 find_tables 首次调用会往 stdout 打一行推荐 layout 包的提示，
# 会把批量进度表冲乱；库自带关闭开关（1.27+）。老版本没有这个函数就跳过。
_no_hint = getattr(fitz, "no_recommend_layout", None)
if callable(_no_hint):
    _no_hint()

# 大表判据：行数 ≥ 5。22 页 FAT 附录的源表普遍 8~30 行，碎片多为 1~2 行（§7.2 第 2 条）
BIG_TABLE_ROWS = 5


# ---------------------------------------------------------------- 文件事实
@dataclass
class DocxFacts:
    text: str = ""
    tables: list[tuple[int, int]] | None = None
    images: int = 0

    def __post_init__(self) -> None:
        if self.tables is None:
            self.tables = []


def docx_facts(path: Path, *, drop_toc: bool = False) -> DocxFacts:
    """一次打开拿齐 docx 侧事实：全文、表格形状、图片数。

    反复 `Document(path)` 要重解析整个包，批量时是纯浪费——这里只打开一次，
    文本走 `qtext.docx_text_of(doc)`（此前那条路径又独立打开了一遍，等于白付一次）。
    """
    doc = Document(str(path))
    return DocxFacts(
        text=qtext.docx_text_of(doc, drop_toc=drop_toc),
        tables=[(len(t.rows), len(t.columns)) for t in doc.tables],
        images=sum(
            1 for el in doc.element.body.iter() if el.tag in (qn("w:drawing"), qn("w:pict"))
        ),
    )


def _pdf_read(
    path: Path, *, with_text: bool = True
) -> tuple[str, list[tuple[int, int]], int, int]:
    """**一次打开**拿齐 PDF 侧事实：文本、表格形状、页数、图片数。

    - 文本：`page.get_text("text")`（PDF→DOCX 源侧的比对文本）
    - 表格：`page.find_tables()`（与旧实现一样依赖线条检测，**无框表同样检测不到**——
      这是 §7.2 的已知误差源，调用方据此判定 `table_detect_unreliable`）
    - 页数 / 图片数：`page_count` 与 `get_images(full=False)`

    `with_text=False` 只抽表格：DOCX→PDF 那条线的文本由 `qc.text.pdf_text` 用 fitz 取
    （要 bbox 才能剥页眉页脚），这份全文本来就要丢掉。

    **2026-12-17 起改用 PyMuPDF**，不再依赖 pdfplumber。门禁看的是大表面积（行数 ≥5），
    实测两种检测器在同一份 22 页样本上大表数完全一致（21/21），判据不受影响；
    变化的只是诊断列（总表数 59 → 48，属碎片识别差异）。
    """
    doc = fitz.open(str(path))
    try:
        parts: list[str] = []
        shapes: list[tuple[int, int]] = []
        images = 0
        for page in doc:
            if with_text:
                parts.append(page.get_text("text"))
            for table in page.find_tables().tables:
                shapes.append((table.row_count, table.col_count))
            images += len(page.get_images(full=False))
        return "\n".join(parts), shapes, doc.page_count, images
    finally:
        doc.close()


def pdf_facts(path: Path, *, with_text: bool = True) -> tuple[str, list[tuple[int, int]]]:
    """PDF 侧事实（文本 + 表格形状）。页数/图片数由 `_pdf_read` 一并取，见上。"""
    text, shapes, _pages, _images = _pdf_read(path, with_text=with_text)
    return text, shapes


# ---------------------------------------------------------------- 指标
def shape_ratio_of(src: list[tuple[int, int]], dst: list[tuple[int, int]]) -> float:
    """按出现顺序逐表比较 `(行, 列)` 的相等占比。

    分母取两侧较大值：个数不同本身就是退化，不能让「只比前 10 张」把结论美化。
    个数相同且逐表相等 → 1.0。
    """
    if not src and not dst:
        return 1.0
    if not src or not dst:
        return 0.0
    # 两侧长度可以不同（分母取较大值），所以这里刻意不做 strict 校验
    matched = sum(1 for a, b in zip(src, dst, strict=False) if a == b)
    return matched / max(len(src), len(dst))


def docx2pdf_metrics(
    src: Path, dst: Path, pages_src: int | None = None
) -> dict[str, float | int | bool | None]:
    """§7.1：页数、文本、表格形状。

    `pages_src` 由引擎从 Word 侧拿到（`ComputeStatistics(2)`），这里不猜；
    拿不到就只报 PDF 页数，不编造 `pages_match`。

    `table_shape_ratio` **仅在表格个数相等时给出**（§7.1 原文就限定「表格个数相同的前提下」）。
    个数不等时置 `None`：表格检测器（PyMuPDF find_tables）会把跨页大表、带框段落切成多张碎片
    （22 页样本实测源 22 张 → PDF 侧 48 张），按位置比形状必然是 0，报 0 等于用检测缺陷冒充内容错误。
    """
    docx = docx_facts(src, drop_toc=True)
    pdf_text = qtext.pdf_text(dst, drop_toc=True)

    src_norm = qtext.normalize(docx.text)
    dst_norm = qtext.normalize(pdf_text.body)

    shapes_src = docx.tables or []
    shapes_pdf = pdf_facts(dst, with_text=False)[1]
    same_count = len(shapes_src) == len(shapes_pdf)
    shape_ratio = shape_ratio_of(shapes_src, shapes_pdf) if same_count else None

    out: dict[str, float | int | bool | None] = {
        "text_ratio": round(qtext.seq_ratio(src_norm, dst_norm), 4),
        "lost_chars": qtext.lost_chars(src_norm, dst_norm),
        "chars_src": len(src_norm),
        "chars_pdf": len(dst_norm),
        "hf_lines_stripped": len(pdf_text.hf_lines),
        "pages_pdf": pdf_text.pages,
        "table_count_src": len(shapes_src),
        "table_count_pdf": len(shapes_pdf),
        "table_shape_ratio": None if shape_ratio is None else round(shape_ratio, 4),
        "table_shape_match": same_count and shapes_src == shapes_pdf,
        # 门禁位：个数不等时为 None（对齐无意义），相等时才给布尔结论
        "table_shape_gate": (shapes_src == shapes_pdf) if same_count else None,
    }
    if pages_src is not None:
        out["pages_src"] = int(pages_src)
        out["pages_match"] = int(pages_src) == pdf_text.pages
    return out


def pdf2docx_metrics(src: Path, dst: Path) -> dict[str, float | int | bool]:
    """§7.2：文本丢失、表格个数与形状、图片数（仅记录）。

    `text_ratio` 是序列相似度，**只作参考**：重建会重排单元格内文字，
    实测同一文档字符零丢失但序列相似度只有 0.76。合格看 `lost_chars`。
    """
    pdf_raw, shapes_pdf, pages_src, images_src = _pdf_read(src)  # 一次打开拿齐
    docx = docx_facts(dst)

    src_norm = qtext.normalize(pdf_raw)
    dst_norm = qtext.normalize(docx.text)

    tables_dst = docx.tables or []
    n_src, n_dst = len(shapes_pdf), len(tables_dst)
    count_ratio = min(n_src, n_dst) / max(n_src, n_dst) if max(n_src, n_dst) else 1.0
    # 大表（行数 ≥ BIG_TABLE_ROWS）才是「内容有没有被吃掉」的信号：
    # 碎片化主要产生单行伪表，两侧个数比因此天然偏低（22 页样本 59 → 77）。
    big_src = sum(1 for r, _ in shapes_pdf if r >= BIG_TABLE_ROWS)
    big_dst = sum(1 for r, _ in tables_dst if r >= BIG_TABLE_ROWS)
    big_ratio = min(big_src, big_dst) / max(big_src, big_dst) if max(big_src, big_dst) else 1.0
    return {
        "text_ratio": round(qtext.seq_ratio(src_norm, dst_norm), 4),
        "lost_chars": qtext.lost_chars(src_norm, dst_norm),
        "extra_chars": qtext.extra_chars(src_norm, dst_norm),
        "chars_src": len(src_norm),
        "chars_dst": len(dst_norm),
        "pages_pdf": pages_src,
        "tables_src": n_src,
        "tables_dst": n_dst,
        "table_count_ratio": round(count_ratio, 4),
        "table_shape_ratio": round(shape_ratio_of(shapes_pdf, tables_dst), 4),
        "table_shape_match": shapes_pdf == tables_dst,
        # 个数不等时按位置比形状没有意义（59 vs 77 必然低），门禁位置 None 交由个数指标说话
        "table_shape_gate": (shapes_pdf == tables_dst) if n_src == n_dst else None,
        "big_tables_src": big_src,
        "big_tables_dst": big_dst,
        "big_table_ratio": round(big_ratio, 4),
        "images_src": images_src,
        "images_dst": docx.images,
    }


# ---------------------------------------------------------------- 判定
def evaluate(kind: JobKind | str, metrics: dict, cfg: Config) -> list[str]:
    """把指标变成警告码。**只产警告，不改 status**——是否合格由回归/使用者判断。

    阈值来自 config（§6），不在这里写死数字，否则改阈值要改代码。
    """
    kind = JobKind(kind)  # 对外容忍字符串（老调用方），对内按枚举分支
    warns: list[str] = []
    if kind is JobKind.DOCX2PDF:
        if metrics.get("pages_match") is False:
            warns.append("pages_mismatch")
        ratio = metrics.get("text_ratio")
        if isinstance(ratio, float) and ratio < cfg.text_min:
            warns.append(f"text_ratio_low: {ratio:.4f} < {cfg.text_min}")
        shape = metrics.get("table_shape_ratio")  # 个数不等时为 None，不判形状
        if metrics.get("table_count_src") and isinstance(shape, float) and shape < cfg.table_min:
            warns.append(f"table_shape_mismatch: {shape:.4f} < {cfg.table_min}")
        if (
            metrics.get("table_count_src")
            and metrics.get("table_count_pdf") is not None
            and metrics["table_count_src"] != metrics["table_count_pdf"]
        ):
            warns.append(
                f"table_count_differs: {metrics['table_count_src']}/{metrics['table_count_pdf']}"
                "（PDF 侧碎片化，形状指标不参与判定）"
            )
    elif kind is JobKind.PDF2DOCX:
        lost = metrics.get("lost_chars")
        if isinstance(lost, int) and lost > 0:
            warns.append(f"text_loss: {lost} chars")
        n_src = metrics.get("tables_src") or 0
        shape = metrics.get("table_shape_ratio")
        # 只在两侧表数相等时判形状：59 vs 77 按位置对齐，低值是计数差异的产物，不是内容错误
        if n_src and metrics.get("table_shape_gate") is False and isinstance(shape, float):
            warns.append(f"table_shape_mismatch: {shape:.4f} < {cfg.pdf2docx_table_shape_min}")
        # 表结构主口径：**大表覆盖**（design.md §7.2 第 2 条）。个数比只作诊断——
        # 22 页 FAT 样本源 59 张 / 产物 77 张、个数比 0.77，但 22 个真实表全部还原，
        # 拿个数比当门槛会把「检测碎片化」记成「内容缺失」（2026-12-09 实测后已废弃）。
        big_ratio = metrics.get("big_table_ratio")
        if (
            (metrics.get("big_tables_src") or 0)
            and isinstance(big_ratio, float)
            and big_ratio < cfg.pdf2docx_big_table_min
        ):
            warns.append(f"big_table_low: {big_ratio:.4f} < {cfg.pdf2docx_big_table_min}")
        if n_src and n_src != (metrics.get("tables_dst") or 0):
            # 诊断信息，不是门禁：让报告说清「两侧个数不同」，避免以后有人以为漏算了
            warns.append(
                f"table_count_differs: {n_src}/{metrics.get('tables_dst')}"
                "（检测碎片化，不作门禁）"
            )
        if not n_src and (metrics.get("tables_dst") or 0) > 0:
            warns.append("table_detect_unreliable")
    return warns
