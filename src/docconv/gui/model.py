"""结果表数据模型（T5.2）。

表格只是 `JobResult` 的一个视图：**不在这里算任何指标**，只做「字段 → 显示文本」的翻译。

**为什么按任务而不是按完成顺序**：并行跑时完成顺序是乱的，一行一行追加会让表格
越来越不像「一份清单」——用户看不出还剩谁、也不知道哪一行是后来才补上的。
所以先把 `Plan` 里的任务整批铺进表格（状态=等待），完成后**原地刷新对应的那一行**。
报告仍然按输入顺序落盘，两边顺序一致。
"""

from __future__ import annotations

from pathlib import Path
from typing import ClassVar

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QColor

from .. import view
from ..models import Job, JobResult, Status
from ..session import Plan

RESULT_ROLE = Qt.ItemDataRole.UserRole + 1
PENDING = "pending"


class ResultsModel(QAbstractTableModel):
    """列只留「结论 + 保真度 + 备注」。

    **没有「引擎」列**：引擎是整批同一个值，显示在结果卡右上角一次就够；
    放进每一行是同一句话重复 N 遍，只会把表格挤窄。

    **备注只放短标签**：完整原因在 tooltip 与双击详情里。实测把
    `empty_file: 0 字节，没有可转换的内容` 这种整句塞进单元格，一屏只能读三行。
    """

    HEADERS = ("状态", "文件", "页数", "文本", "表格", "耗时", "备注")
    STRETCH_COLUMN = 1
    COLUMN_WIDTHS = (72, 300, 78, 66, 66, 58, 190)

    # 短标签表：key 是 reason / 阶段 / 警告名，value 是给人看的两三个字
    REASON_TEXT: ClassVar[dict[str, str]] = {
        "empty_file": "空文件",
        "legacy_doc": "旧格式",
        "password_protected": "需密码",
        "no_text_layer": "无文本层",
        "unreadable": "读不了",
        "not_found": "找不到",
        "cancelled": "已取消",
        "name_conflict": "重名跳过",
        "ignored_file": "锁/隐藏文件",
    }
    STAGE_TEXT: ClassVar[dict[str, str]] = {
        "probe": "探测失败",
        "open": "打不开",
        "convert": "转换失败",
        "save": "保存失败",
        "qc": "核对失败",
    }
    WARN_TEXT: ClassVar[dict[str, str]] = {
        # 工程侧
        "stray_lock_file": "有锁文件",
        "name_collision": "重名改名",
        "missing_font": "缺字体",
        "font_substituted": "字体替换",
        "quality_degraded": "引擎降级",
        "pdf_permission_restricted": "权限受限",
        "degraded_virtual_printer": "打印降级",
        "retried_after_engine_restart": "重试过",
        # 质检侧（键名与 `qc/metrics.evaluate` 一致，不要在这里自创名字）
        "pages_mismatch": "页数不符",
        "page_count_unavailable": "页数未知",
        "text_ratio_low": "文本偏少",
        "text_loss": "丢字符",
        "table_shape_mismatch": "表格变形",
        "big_table_low": "大表偏少",
        "table_count_differs": "表数不同",
        "qc_failed": "核对失败",
        "field_update_failed": "域未更新",
        "output_unreadable": "产物打不开",
        "row_height_patch_failed": "行高未修正",
        "margin_patch_failed": "页边未修正",
    }

    def __init__(self) -> None:
        super().__init__()
        self._jobs: list[Job] = []
        self._order: dict[Path, int] = {}
        self._results: dict[Path, JobResult] = {}
        # 增量计数：每来一条结果就 O(1) 更新。以前 `counts()` 每次都全量重扫，
        # 界面每收一条结果就调用一次 → 大列表上是 O(n²)（2000 份 ≈ 200 万次判断）。
        self._tally: dict[str, int] = dict.fromkeys(
            ("ok", "failed", "skipped", "cancelled", "warned", "done"), 0
        )

    # ------------------------------------------------------------ Qt 接口
    def rowCount(self, parent=QModelIndex()) -> int:  # noqa: N802
        return 0 if parent.isValid() else len(self._jobs)

    def columnCount(self, parent=QModelIndex()) -> int:  # noqa: N802
        return 0 if parent.isValid() else len(self.HEADERS)

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):  # noqa: N802
        if orientation != Qt.Orientation.Horizontal:
            return None
        if role == Qt.ItemDataRole.DisplayRole:
            return self.HEADERS[section]
        if role == Qt.ItemDataRole.TextAlignmentRole:
            return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        return None

    def data(self, index: QModelIndex, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        job = self._jobs[index.row()]
        res = self._results.get(job.src)
        col = index.column()

        if role == RESULT_ROLE:
            return res
        if role == Qt.ItemDataRole.UserRole and col == 0:
            if res is None:
                return PENDING
            # 「取消」不是「跳过」：跳过是文件本身不可处理，取消是用户叫停。
            # 都显示成黄色「跳过」会让人以为这批文件有问题（实测第一版就是这样）。
            return "cancelled" if res.reason == "cancelled" else str(res.status)
        if role == Qt.ItemDataRole.ToolTipRole:
            return self._tooltip(job, res)
        if role == Qt.ItemDataRole.ForegroundRole:
            if col == 0:
                return None  # 状态列由 delegate 上色
            if res is None:
                return QColor("#7C838F")
            if res.status is Status.FAILED:
                return QColor("#FFB4B4")
            if res.status is Status.SKIPPED:
                return QColor("#C9CDD4")
            if res.warnings:
                return QColor("#F0D9A8")
            return None
        if role == Qt.ItemDataRole.TextAlignmentRole and col in (2, 3, 4, 5):
            return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        return self._cell(job, res, col)

    def flags(self, index: QModelIndex):
        base = super().flags(index)
        return base | Qt.ItemFlag.ItemNeverHasChildren if index.isValid() else base

    # ------------------------------------------------------------ 写
    def set_plan(self, plan: Plan) -> None:
        """铺开整份清单。跳过项直接带上结论，转换项等 `update()` 填。"""
        self.beginResetModel()
        jobs = list(plan.jobs) + [r.job for r in plan.skipped]
        jobs.sort(key=lambda j: str(j.src).lower())
        self._jobs = jobs
        self._order = {j.src: i for i, j in enumerate(jobs)}
        self._results = {r.job.src: r for r in plan.skipped}
        self._tally = dict.fromkeys(self._tally, 0)
        for r in plan.skipped:
            self._count(r, +1)
        self.endResetModel()

    def update(self, result: JobResult) -> None:
        idx = self._order.get(result.job.src)
        if idx is None:
            # 理论不该发生（execute 只回传计划内的任务）。兜底追加，总比静默丢一行好。
            self.beginInsertRows(QModelIndex(), len(self._jobs), len(self._jobs))
            self._jobs.append(result.job)
            self._order[result.job.src] = len(self._jobs) - 1
            self.endInsertRows()
            idx = len(self._jobs) - 1
        old = self._results.get(result.job.src)
        if old is not None:  # 同一行被覆盖（重试/重建后重跑）时先把旧结论扣掉
            self._count(old, -1)
        self._results[result.job.src] = result
        self._count(result, +1)
        self.dataChanged.emit(self.index(idx, 0), self.index(idx, len(self.HEADERS) - 1))

    def clear(self) -> None:
        self.beginResetModel()
        self._jobs, self._order, self._results = [], {}, {}
        self._tally = dict.fromkeys(self._tally, 0)
        self.endResetModel()

    def job_at(self, row: int) -> Job | None:
        return self._jobs[row] if 0 <= row < len(self._jobs) else None

    def result_at(self, row: int) -> JobResult | None:
        job = self.job_at(row)
        return self._results.get(job.src) if job else None

    def row_of(self, src: Path) -> int | None:
        """按源路径取行号。窗口用它把失败行滚进视野，避免每次全表扫描。"""
        return self._order.get(src)

    def counts(self) -> dict[str, int]:
        """当前计数快照（O(1)）。口径：`skipped` 不含「用户取消」，两者分开报。"""
        t = self._tally
        return {
            "total": len(self._jobs),
            "done": t["done"],
            "ok": t["ok"],
            "failed": t["failed"],
            "skipped": t["skipped"],
            "cancelled": t["cancelled"],
            "pending": len(self._jobs) - t["done"],
            "warned": t["warned"],
        }

    def _count(self, result: JobResult, sign: int) -> None:
        """把一条结果计入/移出统计（`sign` = +1 记入，-1 撤销）。"""
        t = self._tally
        t["done"] += sign
        if result.status is Status.OK:
            t["ok"] += sign
            if result.warnings:
                t["warned"] += sign
        elif result.status is Status.FAILED:
            t["failed"] += sign
        elif result.status is Status.SKIPPED:
            if result.reason == "cancelled":
                t["cancelled"] += sign
            else:
                t["skipped"] += sign

    # ------------------------------------------------------------ 文本
    def _cell(self, job: Job, r: JobResult | None, col: int) -> str:
        if col == 1:
            return job.display
        if not r:
            # 还没轮到：整行留白，只留「状态 + 文件名」。一屏 11 个「-」纯属噪音。
            return ""
        m = r.metrics
        if col == 2:
            return view.pages_cell(m)
        if col == 3:
            return view.text_ratio_cell(m)
        if col == 4:
            return view.tables_cell(m)
        if col == 5:
            return view.duration_cell(r)
        if col == 6:
            return self._note(r)
        return ""

    @classmethod
    def _note(cls, r: JobResult | None) -> str:
        """备注只给短标签，多个用「, 」连。完整句子一律进 tooltip。"""
        if r is None:
            return ""
        tags: list[str] = []
        if r.error_stage:
            tags.append(cls.STAGE_TEXT.get(r.error_stage, "失败"))
        elif r.reason:
            tags.append(cls.REASON_TEXT.get(r.reason, r.reason))
        for w in r.warnings:
            key = view.warning_key(w)
            cls._add_unique(tags, cls.WARN_TEXT.get(key, key))
        return ", ".join(t for t in tags if t)

    @staticmethod
    def _add_unique(tags: list[str], text: str) -> None:
        if text and text not in tags:
            tags.append(text)

    def _tooltip(self, job: Job, r: JobResult | None) -> str:
        lines = [job.display, f"源：{job.src}", f"产物：{job.dst}"]
        if r is None:
            lines.append("状态：等待转换")
            return "\n".join(lines)
        if r.error_message:
            lines.append(f"错误：{r.error_stage}:{r.error_type} — {r.error_message[:400]}")
        if r.error_code:
            lines.append(f"HRESULT：0x{r.error_code:08X}")
        if r.warnings:
            lines.append("警告：" + "; ".join(r.warnings))
        if r.metrics:
            keys = ("pages_src", "pages_pdf", "text_ratio", "lost_chars", "chars_src", "chars_dst")
            lines.append("指标：" + ", ".join(f"{k}={r.metrics[k]}" for k in keys if k in r.metrics))
        return "\n".join(lines)
