"""展示层口径（`view.py`）：CLI 与 GUI 共用的那一份「结论 → 字」。

这一层独立出来就是为了「只测一次」。以前的规则散在两处，谁都不敢改——
改了控制台好看，界面就歪；改了界面，报告就对不上。所以这里把边界情况一次钉死：
缺指标、只有一侧、门禁不过、`bool` 混进数值、CJK 全角对齐。
"""

from __future__ import annotations

from pathlib import Path

import pytest

from docconv import view
from docconv.models import Job, JobKind, JobResult, Status


def _result(tmp_path: Path, **kw) -> JobResult:
    job = Job(
        src=(tmp_path / "a.docx").resolve(),
        dst=(tmp_path / "out" / "a.pdf").resolve(),
        kind=JobKind.DOCX2PDF,
    )
    return JobResult(job=job, status=kw.pop("status", Status.OK), **kw)


# ---------------------------------------------------------------- 页数
@pytest.mark.parametrize(
    ("metrics", "want"),
    [
        ({}, "-"),
        ({"pages_pdf": 22}, "22"),
        ({"pages_pdf": 22, "pages_src": 22}, "22/22"),
        ({"pages_pdf": 22, "pages_src": 22, "pages_match": True}, "22/22"),
        ({"pages_pdf": 21, "pages_src": 22, "pages_match": False}, "21/22 !"),
    ],
)
def test_pages_cell(metrics: dict, want: str) -> None:
    assert view.pages_cell(metrics) == want


# ---------------------------------------------------------------- 表格
@pytest.mark.parametrize(
    ("metrics", "want"),
    [
        ({}, "-"),
        ({"table_count_pdf": 3}, "-/3"),
        ({"table_count_src": 3, "table_count_pdf": 3}, "3/3"),
        ({"table_count_src": 3, "table_count_pdf": 2, "table_shape_gate": False}, "3/2 !"),
        ({"tables_src": 22, "tables_dst": 22}, "22/22"),
        ({"tables_src": 22, "tables_dst": 20, "table_shape_gate": False}, "22/20 !"),
    ],
)
def test_tables_cell(metrics: dict, want: str) -> None:
    assert view.tables_cell(metrics) == want


# ---------------------------------------------------------------- 一致率 / 耗时
@pytest.mark.parametrize(
    ("metrics", "want"),
    [
        ({}, "-"),
        ({"text_ratio": 1.0}, "100.0%"),
        ({"text_ratio": 0.99851}, "99.9%"),
        ({"text_ratio": None}, "-"),
        ({"text_ratio": True}, "-"),  # bool 也是 int，不能显示成 100.0%
    ],
)
def test_text_ratio_cell(metrics: dict, want: str) -> None:
    assert view.text_ratio_cell(metrics) == want


def test_duration_cell(tmp_path: Path) -> None:
    assert view.duration_cell(None) == "-"
    assert view.duration_cell(_result(tmp_path)) == "-", "没跑过不能显示 0.0s"
    assert view.duration_cell(_result(tmp_path, duration_s=1.234)) == "1.2s"


# ---------------------------------------------------------------- 状态 / 警告码
def test_status_text(tmp_path: Path) -> None:
    assert view.status_text(_result(tmp_path, status=Status.OK)) == "OK"
    assert view.status_text(_result(tmp_path, status=Status.FAILED)) == "FAIL"
    assert view.status_text(_result(tmp_path, status=Status.SKIPPED)) == "SKIP"


def test_warning_key() -> None:
    assert view.warning_key("missing_font: 宋体") == "missing_font"
    assert view.warning_key("pages_mismatch") == "pages_mismatch"


# ---------------------------------------------------------------- 控制台宽度
def test_display_width_counts_cjk_as_two() -> None:
    assert view.display_width("ab") == 2
    assert view.display_width("中文") == 4
    assert view.display_width("中a") == 3


def test_pad_aligns_cjk_by_display_width() -> None:
    """"文件" 与 "a" 补到同一列宽后，显示宽度必须相等——否则表格整体错位。"""
    assert view.display_width(view.pad("文件", 10)) == 10
    assert view.display_width(view.pad("a", 10)) == 10


def test_clip_keeps_width_and_marks_ellipsis() -> None:
    assert view.clip("abc", 10) == "abc"
    clipped = view.clip("中文字符串过长需要截断", 8)
    assert clipped.endswith("…")
    assert view.display_width(clipped) <= 8
