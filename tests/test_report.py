"""报告层（T3.7）：JSON 字段完整、CSV 可直接被 Excel 打开、偏差表可用。"""

from __future__ import annotations

import csv
import json
from pathlib import Path

from docconv.models import Job, JobKind, JobResult, Status
from docconv.qc import report


def _result(tmp_path: Path, name: str = "a.docx") -> JobResult:
    job = Job(src=(tmp_path / name).resolve(), dst=(tmp_path / "out.pdf").resolve(), kind=JobKind.DOCX2PDF)
    r = JobResult(job=job, status=Status.OK, engine_used="word", duration_s=1.234)
    r.metrics.update(
        pages_src=2,
        pages_pdf=2,
        pages_match=True,
        text_ratio=0.9999,
        lost_chars=0,
        table_shape_ratio=None,
        table_shape_gate=None,
    )
    r.add_warning("missing_font: 方正小标宋简体")
    return r


def test_json_and_csv_written(tmp_path: Path) -> None:
    results = [_result(tmp_path)]
    json_path, csv_path = report.write_reports(results, tmp_path / "out")
    assert json_path.is_file() and csv_path.is_file()

    payload = json.loads(json_path.read_text(encoding="utf-8"))
    assert payload["schema_version"] == report.SCHEMA_VERSION
    assert payload["summary"]["total"] == 1
    item = payload["results"][0]
    for key in ("job", "status", "engine_used", "duration_s", "metrics", "warnings"):
        assert key in item
    assert item["metrics"]["table_shape_ratio"] is None


def test_csv_has_bom_and_all_metric_columns(tmp_path: Path) -> None:
    _json_path, csv_path = report.write_reports([_result(tmp_path)], tmp_path)
    raw = csv_path.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf"), "Excel 打开中文 CSV 必须有 BOM"

    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        row = next(reader)
    for col in report.BASE_COLUMNS:
        assert col in row
    for col in ("pages_pdf", "pages_match", "text_ratio", "lost_chars", "table_shape_gate"):
        assert col in row, f"CSV 缺指标列 {col}"
    assert row["pages_match"] == "true"
    assert row["file"] == "a.docx"


def test_deviation_rows_lists_only_differences(tmp_path: Path) -> None:
    results = [_result(tmp_path)]
    rows = report.deviation_rows(
        results, {"a.docx": {"pages": 3, "text_ratio": 0.9999}}
    )
    assert rows == [["a.docx", "pages", "3", "2"]]


def test_summary_counts() -> None:
    # 空列表也要给出全零结构，调用方不必判 None
    s = report.summarize([])
    assert s["total"] == 0 and s["pages_mismatch"] == 0


def test_summary_text_ratio_threshold_comes_from_config(tmp_path: Path) -> None:
    """门槛不能写死在报告层：同一个 0.99 的文档，阈值不同结论必须不同。

    以前 `summarize` 里硬编码 0.995，改了 `[qc] text_min` 之后门禁判定与报告汇总
    会各说各话——控制台标了 `!`，JSON 里 `text_ratio_low` 却是 0。
    """
    r = _result(tmp_path)
    r.metrics["text_ratio"] = 0.99

    assert report.summarize([r])["text_ratio_low"] == 1, "默认 0.995 → 判为偏低"
    assert report.summarize([r], text_min=0.98)["text_ratio_low"] == 0, "放宽到 0.98 → 合格"
