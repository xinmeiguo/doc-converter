"""PDF 探针的判定：需要密码 / 仅权限限制 / 无文字层。

探针是「跳过还是转换」的唯一来源，判错一次就是白等或者误报。这里守两条容易退化的点：

1. **跳过不等于什么都不知道**。需打开密码的文件照样能读到页数，报告里不该显示 0 页
   （2026-12-17 修：`info.pages` 的赋值原本在加密判断之后，被 `return` 跳过了）。
2. `permissions` 必须**逐位查**，不能用 `is_encrypted` 或 `permissions != -1`——
   仅权限限制的样本 `is_encrypted` 是 False，未加密文档的 `permissions` 是 -4 而不是 -1。
"""

from __future__ import annotations

from conftest import SAMPLES, require_sample
from docconv.engines.pdf2docx import probe


def test_password_protected_pdf_still_reports_pages() -> None:
    """需打开密码 → 跳过，但页数是客观事实，不能报 0。"""
    info = probe(require_sample(SAMPLES / "pdf_cases" / "加密_需打开密码.pdf"))

    assert info.needs_password is True
    assert info.encrypted is True
    assert info.pages == 1, "加密不影响读取页数；报 0 会让报告说谎"
    assert info.text_chars == 0, "读不到正文才是它被跳过的原因"


def test_permission_restricted_pdf_is_convertible() -> None:
    """仅权限限制（禁打印/禁复制）→ 照常转，只记一条警告。"""
    info = probe(require_sample(SAMPLES / "pdf_cases" / "加密_仅权限限制.pdf"))

    assert info.restricted is True
    assert info.needs_password is False
    assert info.is_scanned is False
    assert info.pages == 1
    assert info.text_chars > 0


def test_scanned_pdf_has_no_text_layer() -> None:
    info = probe(require_sample(SAMPLES / "pdf_cases" / "扫描件_无文字层.pdf"))

    assert info.is_scanned is True
    assert info.text_chars == 0
    assert info.image_ratio > 0.9
    assert info.pages == 1


def test_corrupt_pdf_raises_at_probe_stage() -> None:
    """损坏文件由探针抛错，引擎层把它收敛成 `probe` 阶段失败（不猜原因）。"""
    import fitz
    import pytest

    with pytest.raises(fitz.FileDataError):
        probe(require_sample(SAMPLES / "pdf_cases" / "损坏.pdf"))
