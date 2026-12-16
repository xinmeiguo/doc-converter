"""`JobResult` → 展示文本：CLI 与 GUI 共用的**唯一一份**口径。

页数、表格数、文本一致率的显示规则（`22/22 !`、`源/产物`、`99.5%`）之前在
`cli._row` 与 `gui/model._cell` 里各写了一遍。改一处忘一处，就会出现「控制台说
100%、界面说 99.8%」这种谁都不会立刻发现的分歧——而这两个数字本来就是同一个。

这一层只做字符串翻译：不碰 Qt、不 print、不读文件、不改 `JobResult`。
中文全角对齐也放这里：`表头` 与 `内容` 必须用同一把尺子量宽度，否则表格必然错位。
"""

from __future__ import annotations

import unicodedata
from collections.abc import Mapping

from .models import JobResult

_STATUS_TEXT = {"ok": "OK", "failed": "FAIL", "skipped": "SKIP"}


def status_text(result: JobResult) -> str:
    """控制台的四字状态。界面用原始码（`ok`/`cancelled`）自己上色，见 `gui/model`。"""
    return _STATUS_TEXT.get(str(result.status), str(result.status))


# ---------------------------------------------------------------- 指标单元格
def pages_cell(metrics: Mapping[str, object]) -> str:
    """`产物页/源页`；页数不一致时补 ` !`。只有一侧时只显示那一侧。"""
    pages = metrics.get("pages_pdf")
    if pages is None:
        return "-"
    if "pages_src" not in metrics:
        return str(pages)
    text = f"{pages}/{metrics['pages_src']}"
    return text + (" !" if metrics.get("pages_match") is False else "")


def tables_cell(metrics: Mapping[str, object]) -> str:
    """`源表数/产物表数`，两条转换线的键名不同，这里一次判完；形状门禁不过补 ` !`。"""
    if "tables_dst" in metrics:  # PDF→DOCX
        text = f"{metrics.get('tables_src', '-')}/{metrics['tables_dst']}"
    elif "table_count_pdf" in metrics:  # DOCX→PDF
        text = f"{metrics.get('table_count_src', '-')}/{metrics['table_count_pdf']}"
    else:
        return "-"
    return text + (" !" if metrics.get("table_shape_gate") is False else "")


def text_ratio_cell(metrics: Mapping[str, object]) -> str:
    """文本一致率百分比。`bool` 要排除掉：`True` 也是 int，会显示成 100.0%。"""
    ratio = metrics.get("text_ratio")
    if not isinstance(ratio, (int, float)) or isinstance(ratio, bool):
        return "-"
    return f"{float(ratio) * 100:.1f}%"


def duration_cell(result: JobResult | None) -> str:
    """耗时；没跑过（还没有结果或没计时）就是 `-`，不要显示成 `0.0s` 骗人。"""
    if result is None or not result.duration_s:
        return "-"
    return f"{result.duration_s:.1f}s"


def warning_key(warning: str) -> str:
    """`"missing_font: 宋体"` → `"missing_font"`：短标签按码查表，不按整句猜。"""
    return str(warning).split(":", 1)[0]


# ---------------------------------------------------------------- 控制台宽度
def display_width(text: str) -> int:
    """显示宽度：CJK 全角算 2 列，否则表格在中文文件名上必然错位。"""
    return sum(2 if unicodedata.east_asian_width(c) in ("W", "F") else 1 for c in text)


def pad(text: str, width: int) -> str:
    """按显示宽度右补空格到 `width`（不够就原样返回）。"""
    return text + " " * max(0, width - display_width(text))


def clip(text: str, width: int) -> str:
    """按显示宽度截断并加省略号（流式输出无法先扫一遍算列宽，只能定宽截断）。"""
    if display_width(text) <= width:
        return text
    out, used = "", 0
    for ch in text:
        cw = 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
        if used + cw > width - 1:
            return out + "…"
        out += ch
        used += cw
    return out
