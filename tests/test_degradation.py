"""M3 出口实验：删掉一列表格，回归必须报失败（T3.6 结束条件）。

这是把手工实验固化成测试：复制 case_001 的 src，**外科式**删掉最后一列
（`w:tblGrid` 少一个 `w:gridCol`，每个 `w:tr` 少一个 `w:tc`），
再用同一份已验证产物 `out.pdf` 算指标——表格个数不变、形状变了，
`table_shape_gate` 必须为 False，否则说明指标根本抓不住退化。
"""

from __future__ import annotations

import shutil
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from conftest import GOLDEN
from docconv.qc.metrics import docx2pdf_metrics, docx_facts

CASE = GOLDEN / "case_001_notice_form"


def _drop_last_column(path: Path) -> None:
    doc = Document(str(path))
    tbl = doc.tables[0]._tbl
    grid = tbl.find(qn("w:tblGrid"))
    assert grid is not None
    cols = grid.findall(qn("w:gridCol"))
    assert len(cols) > 1
    grid.remove(cols[-1])
    for tr in tbl.findall(qn("w:tr")):
        cells = tr.findall(qn("w:tc"))
        assert len(cells) > 1
        tr.remove(cells[-1])
    doc.save(str(path))


def test_deleted_column_is_detected(tmp_path: Path) -> None:
    degraded = tmp_path / "degraded.docx"
    shutil.copy(CASE / "src.docx", degraded)

    before = docx_facts(degraded).tables
    assert before == [(13, 6)]

    _drop_last_column(degraded)
    after = docx_facts(degraded).tables
    assert after == [(13, 5)], "外科式删列后形状应为 13×5"

    metrics = docx2pdf_metrics(degraded, CASE / "out.pdf")
    # 个数仍是 1 张，所以形状门禁必须给出「不匹配」，而不是因为个数不同被跳过
    assert metrics["table_count_src"] == metrics["table_count_pdf"] == 1
    assert metrics["table_shape_gate"] is False
    assert metrics["table_shape_ratio"] == 0.0
    assert metrics["text_ratio"] < 0.995
