"""真实引擎端到端（可选）：验证「引擎现状」没有偏离黄金样本。

与 `test_golden.py` 的分工：
  - `test_golden.py` 只读固定产物，任何机器都能跑，抓的是**指标口径**回归；
  - 本文件真的调 Word 导出，抓的是**引擎行为**回归（模板、字体、域更新）。

无可用引擎时 skip，不把环境缺失伪装成失败。WPS 也 skip：它不承诺 G1（§9.9），
拿 WPS 产物对 Word 基准做断言只会制造噪声。
"""

from __future__ import annotations

import json

import pytest

from conftest import GOLDEN, require_sample
from docconv.config import Config
from docconv.models import Job, JobKind, Status
from docconv.pipeline import run_to_pdf

CASES = ("case_001_notice_form", "case_003_toc_merged")


@pytest.mark.e2e
@pytest.mark.parametrize("case_name", CASES)
def test_real_export_matches_golden(case_name: str, tmp_path) -> None:
    case = GOLDEN / case_name
    require_sample(case / "src.docx")
    exp = json.loads((case / "expected.json").read_text(encoding="utf-8"))

    job = Job(
        src=(case / "src.docx").resolve(),
        dst=(tmp_path / "out.pdf").resolve(),
        kind=JobKind.DOCX2PDF,
    )
    cfg = Config()
    cfg.out_dir = tmp_path
    result = run_to_pdf([job], cfg)[0]

    if result.reason == "engine_unavailable":
        pytest.skip("本机无可用 Word/WPS 自动化引擎")
    if result.engine_used == "wps":
        pytest.skip("WPS 不承诺 G1 保真度，真实引擎回归只认 Word")
    assert result.status is Status.OK, f"{result.error_stage}:{result.error_type} {result.error_message}"

    m = result.metrics
    assert m.get("pages_match") is True, f"页数 {m.get('pages_pdf')} != {m.get('pages_src')}"
    assert m.get("lost_chars") == 0, f"丢失字符 {m.get('lost_chars')}"
    assert m.get("text_ratio", 0) >= exp["text_ratio_min"], f"text_ratio {m.get('text_ratio')}"
    assert m.get("table_shape_gate") is exp["table_shape_gate"], (
        f"表格门禁 {m.get('table_shape_gate')} != {exp['table_shape_gate']}"
    )
