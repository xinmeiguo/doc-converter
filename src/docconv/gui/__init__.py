"""图形界面（M5）：PySide6 + 无边框深色窗口（ADR-014 / ADR-016）。

这一层只做三件事：**选输入**、**跑 `session`**、**把 `JobResult` 摆出来**。
任何规划、调度、判定都不许在这里重写一遍——那是最容易让 GUI 与 CLI 分叉的地方。

**glass 效果已取消**（ADR-016）：本机 DWM 接受材质 API 却不绘制，且系统材质与 Qt 半透明
窗口原理互斥；剩下的「Qt 自绘半透明」只是无模糊的淡染色，代价是白底前文字对比度下降。
现在用不透明深色底 + 圆角 + 描边 + 阴影，观感靠形体而不是透明度。
材质实现已移出交付包（`tools/mica_probe.py`，只服务于 ADR-016 的探针），
留给将来确认支持材质的机器再评估。
"""

from __future__ import annotations


def run(argv: list[str] | None = None) -> int:
    """启动界面。延迟导入 PySide6：CLI 用户不该为 GUI 依赖付导入时间。"""
    from .main import run as _run

    return _run(argv)
