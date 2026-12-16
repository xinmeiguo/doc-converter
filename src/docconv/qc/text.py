"""取文本与文本相似度（design.md §7.0 / §7.1）。

本模块只解决「文本怎么取、怎么比」，不碰表格形状、不写报告。

三个坑在这里一次解决（§7.0）：
  1. 目录域：源 docx 里是域占位符、PDF 里是展开条目 —— 由调用方按需剔除，本模块不做猜断。
  2. 页眉页脚：PDF 每页重复，源 docx 不在正文流里 —— `pdf_text()` 默认剥离。
  3. 表格内文字：`doc.paragraphs` 不含表格单元格 —— `docx_text()` 按 body 顺序遍历段落与表格，
     合并单元格按 `w:tc` 元素去重（同一个 tc 会在 `row.cells` 里重复出现）。

相似度有两把尺子，用途不同（§7.2 实测校准）：
  - `seq_ratio`：序列相似度，对**顺序变化**敏感。重建型转换会重排单元格文字，它必然偏低。
  - `lost_chars`：字符多重集差，只问「源里有的字符，目标里还剩下没有」。**合格判定看它**。
"""

from __future__ import annotations

import math
import re
from collections import Counter
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path

import fitz  # PyMuPDF
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

# 零宽字符：Word/WPS 导出、网页复制都会带进来，肉眼不可见但会让比对凭空多出差异
_ZERO_WIDTH = dict.fromkeys(map(ord, "\u200b\u200c\u200d\u2060\ufeff"), None)
_WS = re.compile(r"\s+")
# 页眉页脚重复判定时把数字抹平：页码逐页不同（「第1页共22页」/「第2页共22页」），
# 不抹平就永远达不到「跨页出现 ≥60%」的门槛，每页的页脚文本都会留在正文里。
_DIGITS = re.compile(r"[0-9]+")


def normalize(text: str) -> str:
    """规范化：去零宽、去全部空白（含全角空格 \\u3000）、换行统一。

    **不做**全半角转换、简繁转换、数字格式改写 —— 那些会把真实差异抹平（§7 开头）。
    """
    return _WS.sub("", text.translate(_ZERO_WIDTH))


def seq_ratio(a: str, b: str) -> float:
    """序列相似度，输入应为 `normalize()` 之后的结果。

    `autojunk=False`：difflib 默认对长度 >200 的序列启用「高频元素忽略」启发式，
    表格里大量重复的「｜」「/」会被当成噪声跳过，结果随文档长度跳变、不可复现。
    T3.1 要求同一文本对两次计算完全相同，故显式关掉。
    """
    return SequenceMatcher(None, a, b, autojunk=False).ratio()


def lost_chars(src_norm: str, dst_norm: str) -> int:
    """源里有、目标里没有的字符个数（多重集差）。

    只算 src - dst，不算 dst - src：重建多出来的字符（如 pdf2docx 补的分隔符）不算丢失。
    """
    return sum((Counter(src_norm) - Counter(dst_norm)).values())


def extra_chars(src_norm: str, dst_norm: str) -> int:
    """目标比源多出的字符个数，仅作诊断，不参与合格判定。"""
    return sum((Counter(dst_norm) - Counter(src_norm)).values())


# ---------------------------------------------------------------- DOCX
def _iter_blocks(doc):
    """按 body 顺序产出段落与表格。

    只遍历 `doc.paragraphs` 会漏掉全部表格内容（§7.0 坑 3），指标会虚高。
    """
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def _table_text(table: Table) -> list[str]:
    """表格单元格文字，横向/纵向合并按 `w:tc` 去重。

    合并单元格会让同一个 `_tc` 在 `row.cells` 里重复出现，不去重会把同一段文字数两遍，
    让「丢失字符」算不准。

    **必须把元素本身放进集合，不能用 `id(cell._tc)`**：lxml 的元素代理是临时对象，
    迭代中前一个代理被回收后，后一个元素可能拿到同一个 `id()` —— 实测样本上
    5×4 表格只取到了表头一行，其余 16 格被当成「重复」全部丢掉。

    **嵌套表格必须递归**：`cell.text` 只拼 `cell.paragraphs`，不含单元格里再嵌的表格。
    pdf2docx 在复杂表单里会嵌表（实测 FAT 附录有 99 个 `w:tbl`、顶层只有 22 个），
    不递归就会把整块文字算成「丢失」。
    """
    seen: set = set()
    out: list[str] = []
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            if tc in seen:
                continue
            seen.add(tc)
            out.extend(_cell_text(cell))
    return out


def _cell_text(cell) -> list[str]:
    """单元格自己的段落 + 嵌套表格里的文字。"""
    out: list[str] = []
    for paragraph in cell.paragraphs:
        text = paragraph.text.strip()
        if text:
            out.append(text)
    for table in cell.tables:
        out.extend(_table_text(table))
    return out


def _is_toc(paragraph: Paragraph) -> bool:
    """目录段落：域指令里含 TOC，或段落用了 TOC 1/2/3 这类目录样式。

    源 docx 里 TOC 是**域占位符**（可能是「（目录域：转换为 PDF 前应已更新）」），
    PDF 里却是展开后的实际条目。直接比会把整份目录算成差异（§7.0 坑 1）。
    """
    for el in paragraph._p.iter(qn("w:instrText")):
        if el.text and "TOC" in el.text.upper():
            return True
    for el in paragraph._p.iter(qn("w:fldSimple")):
        if "TOC" in (el.get(qn("w:instr")) or "").upper():
            return True
    try:
        style_id = paragraph.style.style_id or ""
    except Exception:  # noqa: BLE001  样式缺失不影响段落文本
        return False
    return style_id.upper().startswith("TOC")


def docx_text_of(doc, *, drop_toc: bool = False) -> str:
    """从**已打开的** Document 取正文全文。

    有了它，调用方（`qc.metrics.docx_facts`）就不必为了取文本再 `Document(path)`
    解析一遍整个 OOXML 包——那是一份文档里最贵的一次解析。
    """
    parts: list[str] = []
    for block in _iter_blocks(doc):
        if isinstance(block, Paragraph):
            if drop_toc and _is_toc(block):
                continue
            text = block.text.strip()
            if text:
                parts.append(text)
        else:
            parts.extend(_table_text(block))
    return "\n".join(parts)


def docx_text(path: Path, *, drop_toc: bool = False) -> str:
    """正文全文：段落 + 表格单元格，按出现顺序拼接。

    **不含页眉页脚**：它们在 header/footer part 里，与 PDF 逐页重复的那部分对应，
    两侧都剥离才能比（§7.1）。

    `drop_toc=True` 时剔除目录段落——只在「源 docx vs 目标 PDF」这条线上用，
    因为只有这条线存在「源是域占位符、目标是展开条目」的不对称。
    """
    return docx_text_of(Document(str(path)), drop_toc=drop_toc)


# ---------------------------------------------------------------- PDF
# 目录行：点线引导符 + 末尾页码（Word 导出 PDF 的目录条目长这样）。
# 源 docx 侧 TOC 是域占位符、目标 PDF 侧是展开条目，只剔一侧必留上千字符差异（§7.0 坑 1）。
_TOC_LINE = re.compile(r"(?:\.{3,}|…{2,}|·{3,}|-{4,})\s*[0-9IVXivx]+\s*$")


def looks_like_toc_line(text: str) -> bool:
    """只认「点线引导符 + 页码」这一种形态。

    不把「目录」「Contents」这个词本身算进来：源 docx 里这个标题是普通段落，
    PDF 侧却是普通文本，剔除它就凭空制造 2 个字符丢失（实测踩过）。
    """
    stripped = text.strip()
    if not stripped:
        return False
    return bool(_TOC_LINE.search(stripped))


@dataclass
class PdfText:
    """PDF 文本的三份视图，供不同指标各取所需。"""

    raw: str = ""
    body: str = ""
    pages: int = 0
    hf_lines: list[str] = field(default_factory=list)  # 被判定为页眉页脚并剔除的行

    @property
    def removed_chars(self) -> int:
        return len(normalize(self.raw)) - len(normalize(self.body))


def pdf_text(
    path: Path,
    *,
    strip_header_footer: bool = True,
    drop_toc: bool = False,
    hf_zone: float = 0.15,
    hf_repeat: float = 0.6,
) -> PdfText:
    """逐页取文本，并按 §7.1 剥离页眉页脚。

    判定规则（design.md §7.1，照抄）：
      跨页出现次数 ≥ 页数 × 0.6，且位于每页顶部/底部 15% 区域内的文本行 → 页眉页脚。

    实现细节：
      - 用 `get_text("dict")` 而不是 `get_text("text")`，因为只有 dict 给出行 bbox，
        没有 bbox 就无法判断「是否在顶部/底部 15% 区域」。
      - **重复判定前把数字抹成 `#`**：页码逐页不同（「第1页共22页」），不抹平就
        永远到不了 60% 门槛，每页的页脚都会留在正文里（实测 22 页文档因此多 440 字符）。
      - 单页 PDF 不做剥离：跨页重复的前提不成立，任何一行都会是「出现了 1 次」。
      - 剔除时**同时要求文本 key 在重复集合里、且本页该行确实位于页眉页脚区域**，
        避免把正文里同名的行一起删掉。
    """
    doc = fitz.open(str(path))
    try:
        pages_lines: list[list[tuple[str, str, int]]] = []  # (key, 原文, zone: 0上 1体 2下)
        for page in doc:
            height = page.rect.height or 1.0
            lines: list[tuple[str, str, int]] = []
            for block in page.get_text("dict").get("blocks", []):
                for line in block.get("lines", []):
                    text = "".join(span.get("text", "") for span in line.get("spans", []))
                    if not text.strip():
                        continue
                    norm = normalize(text)
                    if not norm:
                        continue
                    _, y0, _, y1 = line["bbox"]
                    if y1 <= height * hf_zone:
                        zone = 0
                    elif y0 >= height * (1.0 - hf_zone):
                        zone = 2
                    else:
                        zone = 1
                    lines.append((_DIGITS.sub("#", norm), text, zone))
            pages_lines.append(lines)

        pages = len(pages_lines)
        removed: set[str] = set()
        if strip_header_footer and pages >= 2:
            counts = Counter(k for lines in pages_lines for k, _, z in lines if z != 1)
            need = max(2, math.ceil(pages * hf_repeat))
            removed = {k for k, c in counts.items() if c >= need}

        raw_parts: list[str] = []
        body_parts: list[str] = []
        for lines in pages_lines:
            raw_parts.append("\n".join(t for _, t, _ in lines))
            body_parts.append(
                "\n".join(
                    t
                    for k, t, z in lines
                    if not (z != 1 and k in removed) and not (drop_toc and looks_like_toc_line(t))
                )
            )
        return PdfText(
            raw="\n".join(raw_parts),
            body="\n".join(body_parts),
            pages=pages,
            hf_lines=sorted({t for lines in pages_lines for k, t, z in lines if z != 1 and k in removed}),
        )
    finally:
        doc.close()
