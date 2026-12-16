"""PDF→DOCX 表结构门禁的口径（design.md §7.2）。

判据是**大表覆盖**（行数 ≥5），不是表个数比。依据来自实测：22 页 FAT 样本 PDF 侧检出
59 张、产物 77 张（个数比 0.77），但源文档 22 张真实表**全部**还原——个数比低是检测器
把复选框框线、带框段落当成表，属于「结构等价、对象类型不同」，不是内容缺失。

2026-12-16 之前代码仍用 `pdf2docx_table_count_min = 0.90` 卡个数比，与文档口径相反，
每一份复杂样本都会亮一次假警报。这里把改正后的行为钉住。
"""

from __future__ import annotations

import pytest

from conftest import GOLDEN, require_sample
from docconv.config import Config
from docconv.models import JobKind
from docconv.qc import metrics


def _metrics(**overrides) -> dict:
    """一份「碎片化但内容完整」的典型指标（取自 22 页 FAT 实测）。"""
    base = {
        "tables_src": 59,
        "tables_dst": 77,
        "table_count_ratio": 0.7662,
        "big_tables_src": 21,
        "big_tables_dst": 20,
        "big_table_ratio": 0.9524,
        "table_shape_gate": None,
        "table_shape_ratio": 0.6,
        "lost_chars": 0,
        "text_ratio": 0.86,
    }
    base.update(overrides)
    return base


def test_fragmented_counts_alone_do_not_fail() -> None:
    """个数比 0.77 但大表覆盖 0.95 → 不产生门禁警告，只留一条说明。"""
    warns = metrics.evaluate(JobKind.PDF2DOCX, _metrics(), Config())

    assert not [w for w in warns if w.startswith(("big_table_low", "table_count_low"))]
    assert any(w.startswith("table_count_differs") for w in warns), "个数不同要说明，但不判失败"


def test_low_big_table_coverage_is_flagged() -> None:
    """真把大表吃掉了才该报警：21 张只剩 5 张。"""
    warns = metrics.evaluate(
        JobKind.PDF2DOCX, _metrics(big_tables_dst=5, big_table_ratio=0.2381), Config()
    )
    assert any(w.startswith("big_table_low") for w in warns)


def test_big_table_threshold_comes_from_config() -> None:
    """阈值来自 [qc] pdf2docx_big_table_min，不在代码里写死。"""
    cfg = Config()
    cfg.pdf2docx_big_table_min = 0.5
    warns = metrics.evaluate(
        JobKind.PDF2DOCX, _metrics(big_tables_dst=15, big_table_ratio=0.7143), cfg
    )
    assert not any(w.startswith("big_table_low") for w in warns)


def test_perfect_match_produces_no_warnings() -> None:
    warns = metrics.evaluate(
        JobKind.PDF2DOCX,
        _metrics(
            tables_src=1,
            tables_dst=1,
            table_count_ratio=1.0,
            big_tables_src=1,
            big_tables_dst=1,
            big_table_ratio=1.0,
            table_shape_gate=True,
            table_shape_ratio=1.0,
        ),
        Config(),
    )
    assert warns == []


def test_table_detect_unreliable_still_reported() -> None:
    """PDF 侧一张表都没检出、产物却有表 → 仍是「检测不可靠」，与门禁无关。"""
    warns = metrics.evaluate(
        JobKind.PDF2DOCX,
        _metrics(tables_src=0, tables_dst=3, big_tables_src=0, big_table_ratio=1.0),
        Config(),
    )
    assert "table_detect_unreliable" in warns


# ---------------------------------------------------------------- 配置键改名
def test_deprecated_key_tells_you_what_to_use(tmp_path) -> None:
    """老配置里的 `pdf2docx_table_count_min` 要报出替代键，而不是含糊的「未知配置项」。"""
    config = tmp_path / "config.toml"
    config.write_text("[qc]\npdf2docx_table_count_min = 0.9\n", encoding="utf-8")

    with pytest.raises(ValueError, match="pdf2docx_big_table_min"):
        Config.load(config)


def test_new_key_is_accepted(tmp_path) -> None:
    config = tmp_path / "config.toml"
    config.write_text("[qc]\npdf2docx_big_table_min = 0.8\n", encoding="utf-8")
    assert Config.load(config).pdf2docx_big_table_min == 0.8


# ---------------------------------------------------------------- 真实样本回归
def test_real_fat_sample_is_not_flagged_for_fragmentation() -> None:
    """22 页真实样本端到端：只剩「表数不同（不作门禁）」的说明。"""
    case = GOLDEN / "case_005_fat_pdf"
    src = require_sample(case / "src.pdf")
    dst = require_sample(case / "out.docx")

    result = metrics.pdf2docx_metrics(src, dst)
    warns = metrics.evaluate(JobKind.PDF2DOCX, result, Config())

    assert result["lost_chars"] == 0, "内容零丢失"
    assert result["big_table_ratio"] >= 0.90, f"大表覆盖应达标：{result['big_table_ratio']}"
    assert not [w for w in warns if w.startswith(("big_table_low", "table_count_low"))]
    assert any(w.startswith("table_count_differs") for w in warns)
