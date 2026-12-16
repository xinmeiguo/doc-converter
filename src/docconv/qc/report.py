"""报告落盘（design.md §7 / task.md T3.7）。

产物三份，用途不同：
  - `_report.json`：机器读，保留每个 JobResult 的完整字段（含 metrics 全键）。
  - `_report.csv`：Excel 读，一行一文件，列 = 固定诊断列 + metrics 键的并集。
    **必须 `utf-8-sig`**：不带 BOM 的 UTF-8 在中文 Windows 的 Excel 里会整列乱码。
  - 控制台：一行一文件，跑的过程中流式打印（`cli.print_row`），结束后打印汇总。

报告层只读 `JobResult`，不回头查文件系统（design.md §2.2）。
"""

from __future__ import annotations

import csv
import json
import time
from datetime import datetime
from pathlib import Path

from ..config import Config
from ..models import JobKind, JobResult, Status

SCHEMA_VERSION = 1

# 阈值不在本模块写死：默认值取内置配置，真正跑批时由 `session.finalize` 传入实际 cfg。
# 之前这里硬编码 0.995，改了 config 的 text_min 后报告汇总会跟门禁判定对不上。
_DEFAULT_TEXT_MIN = Config().text_min

# 固定列：先诊断、后指标。顺序稳定，方便 Excel 里拉透视表
BASE_COLUMNS = [
    "status",
    "file",
    "kind",
    "engine",
    "duration_s",
    "error_stage",
    "error_type",
    "error_message",
    "reason",
    "warnings",
]


def _metric_cell(value: object) -> str:
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, float):
        return f"{value:.4f}".rstrip("0").rstrip(".") or "0"
    return "" if value is None else str(value)


def metric_columns(results: list[JobResult]) -> list[str]:
    """所有结果里出现过的指标键，排序后作为 CSV 尾部列。"""
    keys: set[str] = set()
    for r in results:
        keys.update(r.metrics)
    return sorted(keys)


def write_reports(
    results: list[JobResult], out_dir: Path, *, text_min: float = _DEFAULT_TEXT_MIN
) -> tuple[Path, Path]:
    """写 `_report.json` 与 `_report.csv`，返回两个路径。"""
    out_dir.mkdir(parents=True, exist_ok=True)
    json_path = out_dir / "_report.json"
    csv_path = out_dir / "_report.csv"

    payload = {
        "schema_version": SCHEMA_VERSION,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "summary": summarize(results, text_min=text_min),
        "results": [r.to_dict() for r in results],
    }
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    cols = metric_columns(results)
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=BASE_COLUMNS + cols, extrasaction="ignore")
        writer.writeheader()
        for r in results:
            row = {
                "status": str(r.status),
                "file": r.job.display,
                "kind": str(r.job.kind),
                "engine": r.engine_used or "",
                "duration_s": f"{r.duration_s:.3f}",
                "error_stage": str(r.error_stage) if r.error_stage else "",
                "error_type": r.error_type or "",
                "error_message": r.error_message or "",
                "reason": r.reason or "",
                "warnings": "; ".join(r.warnings),
            }
            row.update({k: _metric_cell(v) for k, v in r.metrics.items()})
            writer.writerow(row)
    return json_path, csv_path


def summarize(results: list[JobResult], *, text_min: float = _DEFAULT_TEXT_MIN) -> dict[str, object]:
    """汇总：按状态计数 + 质检失败项计数。控制台与 JSON 共用，避免数字对不上。"""
    ok = sum(1 for r in results if r.status is Status.OK)
    failed = sum(1 for r in results if r.status is Status.FAILED)
    skipped = sum(1 for r in results if r.status is Status.SKIPPED)
    return {
        "total": len(results),
        "ok": ok,
        "failed": failed,
        "skipped": skipped,
        "pages_mismatch": sum(1 for r in results if r.metrics.get("pages_match") is False),
        "text_loss": sum(1 for r in results if (r.metrics.get("lost_chars") or 0) > 0),
        "text_ratio_low": sum(
            1
            for r in results
            if r.job.kind is JobKind.DOCX2PDF
            and isinstance(r.metrics.get("text_ratio"), float)
            and r.metrics["text_ratio"] < text_min
        ),
        "table_shape_mismatch": sum(
            1 for r in results if r.metrics.get("table_shape_gate") is False
        ),
        "elapsed_s": round(sum(r.duration_s for r in results), 3),
        "finished_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "wall_clock_note": "elapsed_s 为各文件耗时之和，不等于整批墙钟时间",
    }


def deviation_rows(
    results: list[JobResult], expected: dict[str, dict]
) -> list[list[str]]:
    """回归用偏差表：实际值 vs expected.json。

    `expected` 以 `file`（相对路径）为键，值形如 `{"pages": 22, "tables": [[30, 8]], ...}`。
    只列**有差异**的项，全对时返回空表——回归输出不该被 200 行「一致」淹没。
    """
    rows: list[list[str]] = []
    for r in results:
        exp = expected.get(r.job.display)
        if not exp:
            continue
        tables = (
            r.metrics.get("tables_src")
            if "tables_src" in r.metrics
            else r.metrics.get("table_count_src")
        )
        actual = {
            "pages": r.metrics.get("pages_pdf"),
            "tables": tables,
            "text_ratio": r.metrics.get("text_ratio"),
            "lost_chars": r.metrics.get("lost_chars"),
        }
        for key, want in exp.items():
            got = actual.get(key)
            if got != want:
                rows.append([r.job.display, key, str(want), str(got)])
    return rows


def stamp() -> str:
    """稳定可读的时间戳（报告名、日志用）。"""
    return time.strftime("%Y-%m-%d %H:%M:%S")
