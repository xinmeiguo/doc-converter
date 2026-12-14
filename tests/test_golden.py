"""黄金样本回归（T3.5 / T3.6）。

每个 case 目录 = `src`（原始文档）+ `product`（已验证的产物）+ `expected.json`（人工核对过的基准）。
测试只读不转换，因此**不依赖 Word**，`pytest tests/` 在任何机器上都能跑。

退化检出：把 src 改坏（如删掉一列表格）后，指标必然偏离 expected，
本文件的断言会失败，`pytest_terminal_summary` 打出偏差表。
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from conftest import GOLDEN
from docconv.qc import text as qtext
from docconv.qc.metrics import docx2pdf_metrics, docx_facts, pdf2docx_metrics, pdf_facts

CASES = sorted(p for p in GOLDEN.iterdir() if (p / "expected.json").is_file())


def _load(case: Path) -> dict:
    return json.loads((case / "expected.json").read_text(encoding="utf-8"))


def _missing(case: Path) -> list[str]:
    """返回缺失的样本/产物文件名。

    客户 GMP 原件不随仓库分发（`.gitignore` 已排除），克隆下来只有
    `expected.json` 与 `notes.md`。缺件时跳过而非失败 —— 指标本身仍然
    可读，说明基准是怎么定的；本地把原件放回对应目录即可恢复完整回归。
    """
    exp = _load(case)
    return [n for n in (exp["src"], exp["product"]) if not (case / n).is_file()]


def _record(dev: list[list[str]], case: str, metric: str, want, got) -> None:
    if got != want:
        dev.append([case, metric, str(want), str(got)])


def _record_ge(dev: list[list[str]], case: str, metric: str, want, got) -> None:
    if got is None or got < want:
        dev.append([case, metric, f">={want}", str(got)])


def _record_le(dev: list[list[str]], case: str, metric: str, want, got) -> None:
    if got is None or got > want:
        dev.append([case, metric, f"<={want}", str(got)])


@pytest.mark.parametrize("case", CASES, ids=lambda p: p.name)
def test_golden_matches_expected(case: Path, deviations: list[list[str]]) -> None:
    missing = _missing(case)
    if missing:
        pytest.skip(f"客户样本未随仓库分发：{', '.join(missing)}（本地放回即可恢复）")
    exp = _load(case)
    name = case.name
    # 断言只看本用例的偏差；`deviations` 是会话级汇总，只负责末尾打表。
    # 两者混用会让第一个失败用例把后面所有用例都带红（已踩过）。
    dev: list[list[str]] = []

    if exp["kind"] == "docx2pdf":
        src, product = case / exp["src"], case / exp["product"]
        facts = docx_facts(src, drop_toc=True)
        metrics = docx2pdf_metrics(src, product)

        _record(dev, name, "pages", exp["pages"], metrics["pages_pdf"])
        _record(dev, name, "src_tables", [tuple(x) for x in exp["src_tables"]], facts.tables)
        _record(
            dev, name, "src_text_chars", exp["src_text_chars"],
            len(qtext.normalize(facts.text)),
        )
        _record_le(dev, name, "lost_chars", exp["lost_chars_max"], metrics["lost_chars"])
        _record_ge(dev, name, "text_ratio", exp["text_ratio_min"], metrics["text_ratio"])
        _record(dev, name, "table_count_src", exp["table_count_src"], metrics["table_count_src"])
        _record(dev, name, "table_count_pdf", exp["table_count_pdf"], metrics["table_count_pdf"])
        _record(dev, name, "table_shape_gate", exp["table_shape_gate"], metrics["table_shape_gate"])
    else:
        src, product = case / exp["src"], case / exp["product"]
        metrics = pdf2docx_metrics(src, product)
        pdf_shapes = pdf_facts(src)[1]

        _record(dev, name, "pages", exp["pages"], metrics["pages_pdf"])
        _record(dev, name, "pdf_tables", [tuple(x) for x in exp["pdf_tables"]], pdf_shapes)
        _record(dev, name, "pdf_text_chars", exp["pdf_text_chars"], metrics["chars_src"])
        _record_le(dev, name, "lost_chars", exp["lost_chars_max"], metrics["lost_chars"])
        _record_ge(dev, name, "text_ratio", exp["text_ratio_min"], metrics["text_ratio"])
        _record_ge(
            dev, name, "table_count_ratio", exp["table_count_ratio_min"], metrics["table_count_ratio"]
        )
        _record_ge(dev, name, "big_tables_dst", exp["big_tables_min"], metrics["big_tables_dst"])
        _record(dev, name, "table_shape_gate", exp["table_shape_gate"], metrics["table_shape_gate"])

    deviations.extend(dev)
    assert not dev, f"{name} 偏离 expected.json 共 {len(dev)} 项，详见末尾偏差表"


def test_golden_cases_exist() -> None:
    """T3.5 要求 ≥5 例，防止有人删样本把回归悄悄弱化。"""
    assert len(CASES) >= 5, f"黄金样本只有 {len(CASES)} 例，至少 5 例"
    for case in CASES:
        assert (case / "notes.md").is_file(), f"{case.name} 缺 notes.md"
        assert (case / "expected.json").is_file()
