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

# 合成样本（samples/make_sample.py 生成，随仓库分发）。
# 需要「任意一份能用的 docx/pdf」的测试一律用它 —— 客户原件不入库。
SAMPLES = ROOT / "samples"


def require_sample(path: Path) -> Path:
    """样本缺失时跳过：客户原件不随仓库分发，缺件不该让构建变红。"""
    if not path.is_file():
        pytest.skip(f"样本未随仓库分发：{path.relative_to(ROOT)}")
    return path


def pytest_configure(config: pytest.Config) -> None:
    config._docconv_deviations = []  # type: ignore[attr-defined]


def _com_engine_available() -> bool:
    """本机是否注册了 Word / WPS 的 COM 类。

    只查注册表，不启动任何进程 —— e2e 用例在 CI（无 Office）上必须跳过，
    否则会以 `Class not registered` 直接失败，把构建卡红。
    """
    import winreg

    if os.environ.get("DOCCONV_FORCE_NO_ENGINE") == "1":  # 验证 CI 行为用
        return False
    for progid in ("Word.Application", "KWps.Application"):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID"):
                return True
        except OSError:
            continue
    return False


E2E_AVAILABLE = _com_engine_available()


def pytest_collection_modifyitems(config: pytest.Config, items: list[pytest.Item]) -> None:
    """`e2e` 用例依赖本机 Office；没引擎时整体跳过（pytest.ini 承诺的自动 skip 在此兑现）。"""
    if E2E_AVAILABLE:
        return
    skip = pytest.mark.skip(reason="本机未注册 Word/WPS COM（无 Office，e2e 用例跳过）")
    for item in items:
        if "e2e" in item.keywords:
            item.add_marker(skip)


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
