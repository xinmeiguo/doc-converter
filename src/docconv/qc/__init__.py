"""质检层（design.md §7）：只读产物，不参与转换。

`text` 负责「怎么取文本」，`metrics` 负责「算什么指标」，`report` 负责「怎么落盘」。
三者不许互相越界：引擎不在这里改文件，指标不在这里写报告。
"""

from . import metrics, report, text

__all__ = ["metrics", "report", "text"]
