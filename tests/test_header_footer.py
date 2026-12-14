"""页眉页脚剥离（T3.2）。

现场造一份「每页固定页眉 + 页脚带不同页码」的 3 页 PDF：
- 剥离前，页眉每页重复、页脚逐页不同（页码），文本相似度被拉低；
- 剥离后，只剩正文，相似度应明显上升。

用自造 PDF 而不是真实件，是为了让判据完全可控：真实件的页脚往往混着双语标语，
「应该剥掉哪几行」本身就有争议，不适合当回归基准。
"""

from __future__ import annotations

from pathlib import Path

import fitz
import pytest

from docconv.qc import text as qtext


def _make_pdf(path: Path, pages: int = 3) -> list[str]:
    doc = fitz.open()
    bodies: list[str] = []
    try:
        for i in range(1, pages + 1):
            page = doc.new_page(width=595, height=842)
            page.insert_text((72, 40), "ACME CONFIDENTIAL", fontsize=10)
            page.insert_text((72, 800), f"Page {i} of {pages}", fontsize=9)
            body = f"Section {i} body text for header footer stripping test."
            page.insert_text((72, 200), body, fontsize=11)
            bodies.append(body)
        doc.save(str(path))
    finally:
        doc.close()
    return bodies


def test_header_footer_stripped(tmp_path: Path) -> None:
    pdf = tmp_path / "hf.pdf"
    bodies = _make_pdf(pdf)
    info = qtext.pdf_text(pdf)

    assert "ACME CONFIDENTIAL" not in info.body
    for i in range(1, 4):
        assert f"Page {i} of 3" not in info.body
    for body in bodies:
        assert body in info.body
    # 页眉 1 种 + 页脚 3 种（页码不同但数字被抹平，判定为同一模板）
    assert len(info.hf_lines) == 4

    # 剥离确实提高相似度：源侧只有正文
    source = qtext.normalize("\n".join(bodies))
    raw_ratio = qtext.seq_ratio(source, qtext.normalize(info.raw))
    body_ratio = qtext.seq_ratio(source, qtext.normalize(info.body))
    assert body_ratio > raw_ratio
    print(f"\nT3.2 实测：剥离前 text_ratio={raw_ratio:.4f}，剥离后={body_ratio:.4f}")


def test_single_page_never_stripped(tmp_path: Path) -> None:
    """单页没有「跨页重复」可言，剥离会误删正文首行。"""
    pdf = tmp_path / "one.pdf"
    _make_pdf(pdf, pages=1)
    info = qtext.pdf_text(pdf)
    assert info.hf_lines == []
    assert "ACME CONFIDENTIAL" in info.body


def test_body_line_in_header_zone_kept_when_not_repeated(tmp_path: Path) -> None:
    """顶部 15% 区域里只出现一次的正文（如大标题）不能被当成页眉删掉。"""
    pdf = tmp_path / "mixed.pdf"
    doc = fitz.open()
    try:
        for i in range(1, 4):
            page = doc.new_page(width=595, height=842)
            page.insert_text((72, 40), "ACME CONFIDENTIAL", fontsize=10)
            page.insert_text((72, 200), f"Body {i}", fontsize=11)
        # 第 1 页顶部再放一行只出现一次的标题（仍在 15% 区域内）
        doc[0].insert_text((72, 80), "UNIQUE TITLE", fontsize=14)
        doc.save(str(pdf))
    finally:
        doc.close()

    info = qtext.pdf_text(pdf)
    assert "UNIQUE TITLE" in info.body
    assert "ACME CONFIDENTIAL" not in info.body


@pytest.mark.parametrize("pages", [2, 5])
def test_repeat_threshold(pages: int, tmp_path: Path) -> None:
    """页眉在 100% 页面出现 → 剥；页脚页码抹平后也是 100%。"""
    pdf = tmp_path / f"p{pages}.pdf"
    _make_pdf(pdf, pages=pages)
    info = qtext.pdf_text(pdf)
    assert "ACME CONFIDENTIAL" not in info.body
    assert len(info.hf_lines) == 1 + pages
