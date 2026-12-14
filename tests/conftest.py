"""pytest 公共设施：路径注入、偏差表收集与输出。

`pytest tests/` 一条命令要能跑完并给出「实际值 vs expected.json」的偏差表（T3.6），
所以偏差不写进日志，而是收集到 config 上，由 `pytest_terminal_summary` 统一打印。
"""

from __future__ import annotations

import os
import sys
import unicodedata
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

# 允许指向另一套样本（M3 出口实验：复制一份样本、改坏其中一例，验证回归会红）
GOLDEN = Path(os.environ.get("DOCCONV_GOLDEN", Path(__file__).resolve().parent / "golden"))


def pytest_configure(config: pytest.Config) -> None:
    config._docconv_deviations = []  # type: ignore[attr-defined]


@pytest.fixture
def deviations(request: pytest.FixtureRequest) -> list[list[str]]:
    """当前会话的偏差行：`[用例, 指标, 期望, 实际]`。"""
    return request.config._docconv_deviations  # type: ignore[attr-defined]


def _w(text: str) -> int:
    return sum(2 if unicodedata.east_asian_width(c) in ("W", "F") else 1 for c in text)


def _pad(text: str, width: int) -> str:
    return text + " " * max(0, width - _w(text))


def pytest_terminal_summary(terminalreporter, exitstatus, config) -> None:
    rows: list[list[str]] = getattr(config, "_docconv_deviations", [])
    terminalreporter.write_sep("=", "实际值 vs expected.json")
    if not rows:
        terminalreporter.write_line("无偏差：全部指标与黄金样本一致。")
        return
    widths = [max(_w(r[i]) for r in rows) for i in range(4)]
    widths = [max(w, _w(h)) for w, h in zip(widths, ("用例", "指标", "期望", "实际"))]
    terminalreporter.write_line("  ".join(_pad(h, w) for h, w in zip(("用例", "指标", "期望", "实际"), widths)))
    terminalreporter.write_line("  ".join("-" * w for w in widths))
    for r in rows:
        terminalreporter.write_line("  ".join(_pad(c, w) for c, w in zip(r, widths)))
