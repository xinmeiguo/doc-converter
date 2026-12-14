"""DOCX 取文本的三个坑（§7.0 坑 3 + 两个实测踩过的变体）。

1. 只遍历 `doc.paragraphs` 会漏掉表格；
2. 合并单元格会让同一个 `w:tc` 在 `row.cells` 里重复出现，不去重会重复计数；
3. `cell.text` 不含**嵌套表格**，pdf2docx 在复杂表单里会嵌表 —— 不递归就整块文字丢失。
"""

from __future__ import annotations

from pathlib import Path

from docx import Document

from docconv.qc import text as qtext
from docconv.qc.metrics import docx_facts


def _build(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("正文第一段")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "左上"
    table.cell(0, 1).text = "右上"
    table.cell(1, 0).text = "左下"
    nested = table.cell(1, 1).add_table(rows=1, cols=2)
    nested.cell(0, 0).text = "嵌套甲"
    nested.cell(0, 1).text = "嵌套乙"

    merged = doc.add_table(rows=2, cols=2)
    merged.cell(0, 0).merge(merged.cell(0, 1)).text = "合并表头"
    merged.cell(1, 0).text = "A"
    merged.cell(1, 1).text = "B"
    doc.save(str(path))


def test_table_and_nested_text_collected(tmp_path: Path) -> None:
    path = tmp_path / "nested.docx"
    _build(path)
    full = qtext.docx_text(path)
    for want in ("正文第一段", "左上", "右上", "左下", "嵌套甲", "嵌套乙", "合并表头", "A", "B"):
        assert want in full, f"缺失：{want}"


def test_merged_cell_counted_once(tmp_path: Path) -> None:
    """合并表头横向跨两列，`row.cells` 会返回同一个 cell 两次，文本只能算一次。"""
    path = tmp_path / "nested.docx"
    _build(path)
    assert qtext.docx_text(path).count("合并表头") == 1


def test_top_level_table_shapes(tmp_path: Path) -> None:
    """形状只数顶层表：嵌套表在 Word 里是独立对象，但 M2 的 77 张口径也是顶层。"""
    path = tmp_path / "nested.docx"
    _build(path)
    facts = docx_facts(path)
    assert facts.tables == [(2, 2), (2, 2)]


def test_paragraph_only_tables_not_leaked(tmp_path: Path) -> None:
    """表格里的段落不能通过 doc.paragraphs 重复计入。"""
    path = tmp_path / "nested.docx"
    _build(path)
    full = qtext.docx_text(path)
    assert full.count("左上") == 1
