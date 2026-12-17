"""质检取数：一次打开、不重复解析（P2 性能改动的**等价性钉子**）。

性能优化最容易出的事故是「快了，但数字变了」。这一组用例把「同一份事实只能有一种取值」
钉死：一次打开的文本必须与单独解析完全一致，只抽表格时必须得到同样的表格形状。
"""

from __future__ import annotations

from pathlib import Path

import fitz
import pytest

from conftest import GOLDEN, SAMPLES, require_sample
from docconv.qc import metrics as qm
from docconv.qc import text as qtext


def test_docx_facts_text_equals_standalone_parse() -> None:
    """`docx_facts` 复用同一个 `Document` 取文本，结果必须与独立解析逐字符相同。"""
    src = require_sample(SAMPLES / "sample_basic.docx")
    assert qm.docx_facts(src).text == qtext.docx_text(src)


def test_docx_facts_drop_toc_equals_standalone_parse() -> None:
    """带目录的样本上，`drop_toc` 这条分支也必须与独立解析一致。"""
    src = require_sample(GOLDEN / "case_003_toc_merged" / "src.docx")
    assert qm.docx_facts(src, drop_toc=True).text == qtext.docx_text(src, drop_toc=True)
    assert qm.docx_facts(src).tables == qm.docx_facts(src).tables  # 形状稳定


def test_pdf_facts_without_text_keeps_shapes() -> None:
    """`with_text=False` 只跳过文本抽取：表格形状必须与全量模式完全一致。"""
    pdf = require_sample(SAMPLES / "sample_basic.pdf")
    text_on, shapes_on = qm.pdf_facts(pdf)
    text_off, shapes_off = qm.pdf_facts(pdf, with_text=False)

    assert text_on.strip(), "样本本身应有文字层，否则这条用例没有意义"
    assert text_off == ""
    assert shapes_off == shapes_on


def test_pdf2docx_metrics_does_not_open_source_extra_times(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """源 PDF 只该开一次：PyMuPDF 一次拿齐文本、表格、页数、图片数。

    历史：曾是三次（pdfplumber 文本+表格、fitz 页数、fitz 图片数），2026-12-16 合并为两次，
    2026-12-17 改用 PyMuPDF 后合并为一次。这条用例防止以后加指标时又各开一次。
    """
    src = require_sample(SAMPLES / "sample_basic.pdf")
    dst = require_sample(SAMPLES / "sample_back.docx")

    opened: list[str] = []
    real_open = fitz.open

    def counting_open(*args, **kwargs):
        opened.append(str(args[0]) if args else str(kwargs))
        return real_open(*args, **kwargs)

    monkeypatch.setattr(fitz, "open", counting_open)
    metrics = qm.pdf2docx_metrics(src, dst)

    assert len(opened) == 1, f"fitz 只该开一次，实际 {opened}"
    assert metrics["pages_pdf"] >= 1
    assert metrics["images_src"] >= 0


def test_metrics_keys_are_stable() -> None:
    """字段名是报告契约：改名会让历史 CSV/回归基准对不上，必须显式改 schema。"""
    src = require_sample(SAMPLES / "sample_basic.docx")
    pdf = require_sample(SAMPLES / "sample_basic.pdf")
    docx2pdf = qm.docx2pdf_metrics(src, pdf)
    assert {
        "pages_pdf",
        "table_count_src",
        "table_count_pdf",
        "table_shape_gate",
        "text_ratio",
        "lost_chars",
    } <= set(docx2pdf)

    back = require_sample(SAMPLES / "sample_back.docx")
    pdf2docx = qm.pdf2docx_metrics(pdf, back)
    assert {"tables_src", "tables_dst", "images_src", "images_dst"} <= set(pdf2docx)


def test_scanned_pdf_facts_are_empty_but_readable() -> None:
    """扫描件（无文字层）在 facts 层要能读出「事实」：文本为空、表格为空，不抛异常。

    加密 PDF 不在此列：需要密码的文件在 `engines/pdf2docx.probe` 就被跳过了，
    事实层永远见不到它（见 `test_isolation` 的 password_protected 用例）。
    """
    pdf = require_sample(SAMPLES / "pdf_cases" / "扫描件_无文字层.pdf")
    text, shapes = qm.pdf_facts(pdf)
    assert text.strip() == ""
    assert shapes == []
    assert Path(pdf).is_file()


def test_qc_does_not_need_pdfplumber(monkeypatch: pytest.MonkeyPatch) -> None:
    """质检链路不得再 import pdfplumber（2026-12-17 依赖瘦身后）。

    `sys.modules["pdfplumber"] = None` 会让任何 import 直接抛 ImportError；
    这条用例保证「依赖清单里删了」不是因为代码其实还用着。
    """
    import sys

    monkeypatch.setitem(sys.modules, "pdfplumber", None)
    monkeypatch.setitem(sys.modules, "pdfminer", None)

    src = require_sample(SAMPLES / "sample_basic.docx")
    pdf = require_sample(SAMPLES / "sample_basic.pdf")
    m = qm.docx2pdf_metrics(src, pdf)
    assert m["table_count_pdf"] >= 1

    back = require_sample(SAMPLES / "sample_back.docx")
    m2 = qm.pdf2docx_metrics(pdf, back)
    assert m2["tables_src"] >= 1
