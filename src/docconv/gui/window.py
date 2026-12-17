"""主窗口（T5.1–T5.5，界面按「简洁」重排后）。

界面上只有两件事：**选输入**、**看结果**。所有转换逻辑都走 `session`，
这里不重复实现任何规划/调度/判定——否则 GUI 与 CLI 迟早给出两套结论。

**这一版刻意砍掉的东西**（用户要求，见 ADR-017）：
- 模式下拉框 → 换成两个动作按钮（DOCX → PDF / PDF → DOCX），点哪个就是哪个方向；
- 并行进程数 → 不再暴露，按文件数与核数自动决定；
- 「质检指标」开关 → 常开（质检是这个工具的价值所在，不该让人手滑关掉）；
- 备注列的长文案 → 只留短标签，完整原因进 tooltip / 双击详情。
"""

from __future__ import annotations

import dataclasses
import logging
import os
from pathlib import Path

from PySide6.QtCore import Qt, QThread, QTimer
from PySide6.QtGui import QCloseEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QFileDialog,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from .. import session
from ..config import Config
from ..models import JobKind, JobResult, Status
from ..session import Plan
from . import theme
from .frameless import GlassWindow
from .model import ResultsModel
from .widgets import Card, SectionHeader, StatusDelegate, TitleBar
from .worker import RunWorker

log = logging.getLogger(__name__)

# 关窗时超时仍未结束的线程：**必须脱离窗口的父子关系**并留一个强引用。
# QThread 以窗口为 parent，窗口析构时会连带销毁它；销毁一个仍在运行的 QThread，
# Qt 会直接 abort（"QThread: Destroyed while thread is still running"）。
_ORPHANED_THREADS: list[QThread] = []

# 文件对话框的过滤器：只列本工具真能处理的格式
FILTER_ALL = "可转换的文件 (*.docx *.docm *.pdf)"
FILTER_DOCX = "Word 文档 (*.docx *.docm)"
FILTER_PDF = "PDF (*.pdf)"


def load_config() -> tuple[Config, str | None]:
    """读 config.toml，失败时退回内置默认并返回原因。

    **界面不能因为配置文件写错就打不开**：pythonw 没有控制台，`Config.load` 抛出的
    ValueError 会让进程静默退出，用户看到的现象是「双击了，没反应」。
    所以这里把异常收敛成一句提示，由窗口在状态行显示（不弹模态框，见 `MainWindow.__init__`）。
    """
    try:
        return Config.load(), None
    except (ValueError, OSError) as exc:
        log.warning("config.toml 不可用，改用内置默认值：%s", exc)
        return Config(), str(exc)


def _dialog_style() -> str:
    """对话框单独上色：QSS 里没给 QMessageBox 定过底，默认会是浅色的系统色。"""
    return (
        "QMessageBox, QDialog { background: #1E2128; }"
        "QLabel { color: #EEF0F4; }"
        "QPushButton { background: rgba(255,255,255,0.08); border: 1px solid rgba(255,255,255,0.14);"
        " border-radius: 8px; padding: 6px 16px; color: #EEF0F4; }"
        "QPushButton:hover { background: rgba(255,255,255,0.14); }"
        "QTextEdit { background: #15171C; color: #E6E8EC; border: 1px solid rgba(255,255,255,0.12);"
        " border-radius: 8px; }"
    )


class MainWindow(GlassWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("docconv · 批量文档转换")
        self._fit_to_screen()

        # 配置在搭界面之前读（要拿 out_dir 等默认值），但失败提示要等界面搭好再弹
        self._cfg, self._cfg_error = load_config()
        # config.toml 里显式写了 [output] dir → 那就是默认输出目录，
        # 不再按「源文件同级建 out」推算（否则用户配了也白配）
        self._out_configured = self._cfg.out_dir != Config().out_dir
        self._sources: list[Path] = []
        self._plan: Plan | None = None
        self._thread: QThread | None = None
        self._worker: RunWorker | None = None
        self._report_json: Path | None = None
        self._last_dir: Path | None = None
        # 输出路径是逐字符输入的：直接重扫会在每个按键上跑一次目录遍历，故做 250 ms 去抖
        self._scan_timer = QTimer(self)
        self._scan_timer.setSingleShot(True)
        self._scan_timer.setInterval(250)
        self._scan_timer.timeout.connect(self._rescan)

        self._build_ui()
        self._set_running(False)
        if self._out_configured:
            self.out_edit.setPlaceholderText(f"默认（config.toml）：{self._cfg.out_dir}")
        if self._cfg_error:
            # 不弹模态框：配置写错是「启动后就能看见」的问题，不值得挡住整个界面——
            # 而且模态框会让任何无人值守的启动（截图、自动化）直接卡死。
            self.summary_label.setText("config.toml 未生效，已用内置默认值")
            self.summary_label.setStyleSheet(f"color: {theme.SKIP};")
            self.summary_label.setToolTip(f"{self._cfg_error}\n\n修好配置文件后重新打开即可。")

    # ------------------------------------------------------------ 布局
    def _fit_to_screen(self) -> None:
        """按屏幕**可用区**定初始尺寸。

        固定 1120×800 在 150% 缩放的 1080p 上等于 1680×1200 物理像素，底部会被任务栏
        吃掉一截（实测）。所以尺寸可以小，但不能超出用户能看见的范围。
        """
        screen = QApplication.primaryScreen()
        if screen is None:
            self.resize(1120, 780)
            return
        avail = screen.availableGeometry()
        width = min(1120, max(900, avail.width() - 60))
        height = min(820, max(600, avail.height() - 60))
        self.resize(width, height)

    def _build_ui(self) -> None:
        root = QVBoxLayout(self.body)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        self.title_bar = TitleBar("docconv", "批量文档转换 · 格式保真优先", self.body)
        root.addWidget(self.title_bar)

        content = QWidget(self.body)
        content.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        col = QVBoxLayout(content)
        col.setContentsMargins(18, 4, 18, 16)
        col.setSpacing(11)

        col.addWidget(self._build_input_card())
        col.addWidget(self._build_result_card(), 1)

        # 最大化时把内容宽度收住并居中：1920 屏上让输入框横跨整屏，阅读动线会散掉。
        # 1560 是「24 寸 1080p 最大化后两侧各留 180」的折中，普通窗口尺寸下完全不生效。
        content.setMaximumWidth(1560)
        holder = QWidget(self.body)
        hlay = QHBoxLayout(holder)
        hlay.setContentsMargins(0, 0, 0, 0)
        hlay.setSpacing(0)
        hlay.addStretch(1)
        # 权重必须远大于两侧：都是 1 的话内容只拿到 1/3 宽度（实测缩成一条）
        hlay.addWidget(content, 100)
        hlay.addStretch(1)
        root.addWidget(holder, 1)

    def _build_input_card(self) -> Card:
        card = Card()
        box = card.box()
        box.addWidget(SectionHeader("输入"))

        grid = QGridLayout()
        grid.setHorizontalSpacing(9)
        grid.setVerticalSpacing(9)
        grid.setColumnStretch(1, 1)

        def label(text: str) -> QLabel:
            lb = QLabel(text)
            lb.setObjectName("stat")
            lb.setFixedWidth(54)
            return lb

        # 输入可以是「一个文件夹」或「若干个具体文件」：两种按钮并排，语义一目了然
        self.src_edit = QLineEdit()
        self.src_edit.setPlaceholderText("选择文件，或选择一个文件夹")
        self.src_edit.setReadOnly(True)
        self.btn_files = QPushButton("选文件…")
        self.btn_dir = QPushButton("选文件夹…")
        for b in (self.btn_files, self.btn_dir):
            b.setFixedWidth(88)

        grid.addWidget(label("源"), 0, 0)
        grid.addWidget(self.src_edit, 0, 1)
        grid.addWidget(self.btn_files, 0, 2)
        grid.addWidget(self.btn_dir, 0, 3)

        self.out_edit = QLineEdit()
        self.out_edit.setPlaceholderText("默认在源旁新建 out 文件夹")
        self.btn_out = QPushButton("浏览…")
        self.btn_out.setFixedWidth(88)

        grid.addWidget(label("输出"), 1, 0)
        grid.addWidget(self.out_edit, 1, 1)
        grid.addWidget(self.btn_out, 1, 2, 1, 2)
        box.addLayout(grid)

        # 一行到底：左边只有「包含子文件夹」，右边是两个方向按钮
        opts = QHBoxLayout()
        opts.setSpacing(10)
        self.chk_recursive = QCheckBox("包含子文件夹")
        self.chk_recursive.setChecked(True)
        self.btn_docx = QPushButton("DOCX → PDF")
        self.btn_pdf = QPushButton("PDF → DOCX")
        for b in (self.btn_docx, self.btn_pdf):
            b.setObjectName("primary")
            b.setMinimumWidth(132)
            b.setEnabled(False)
        self.stat_label = QLabel("")
        self.stat_label.setObjectName("stat")
        opts.addWidget(self.stat_label)
        opts.addWidget(self.chk_recursive)
        opts.addStretch(1)
        opts.addWidget(self.btn_docx)
        opts.addWidget(self.btn_pdf)
        box.addLayout(opts)

        self.btn_files.clicked.connect(self._pick_files)
        self.btn_dir.clicked.connect(self._pick_dir)
        self.btn_out.clicked.connect(self._pick_out)
        self.chk_recursive.stateChanged.connect(self._rescan)
        # 输出目录一变就必须重扫：计划里的 dst 是扫描时算好的，不重扫会写回旧目录
        self.out_edit.textChanged.connect(self._scan_timer.start)
        self.btn_docx.clicked.connect(lambda: self._start(JobKind.DOCX2PDF))
        self.btn_pdf.clicked.connect(lambda: self._start(JobKind.PDF2DOCX))
        return card

    def _build_result_card(self) -> Card:
        card = Card()
        box = card.box()
        self.result_header = SectionHeader("结果", "引擎：—")
        box.addWidget(self.result_header)

        row = QHBoxLayout()
        row.setSpacing(10)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(6)
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        self.progress_label = QLabel("0 / 0")
        self.progress_label.setObjectName("stat")
        self.progress_label.setFixedWidth(66)
        self.btn_stop = QPushButton("停止")
        self.btn_stop.setObjectName("danger")
        self.btn_stop.setFixedWidth(76)
        row.addWidget(self.progress, 1)
        row.addWidget(self.progress_label)
        row.addWidget(self.btn_stop)
        box.addLayout(row)

        self.model = ResultsModel()
        self.table = QTableView()
        self.table.setModel(self.model)
        self.table.setItemDelegateForColumn(0, StatusDelegate(self.table))
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.setWordWrap(False)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(30)
        header = self.table.horizontalHeader()
        header.setHighlightSections(False)
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(
            ResultsModel.STRETCH_COLUMN, QHeaderView.ResizeMode.Stretch
        )
        header.setStretchLastSection(False)
        for i, w in enumerate(ResultsModel.COLUMN_WIDTHS):
            if i != ResultsModel.STRETCH_COLUMN:
                self.table.setColumnWidth(i, w)
        self.table.doubleClicked.connect(self._open_row)
        box.addWidget(self.table, 1)

        foot = QHBoxLayout()
        foot.setSpacing(10)
        self.summary_label = QLabel("")
        self.summary_label.setObjectName("stat")
        self.btn_open_out = QPushButton("打开输出目录")
        self.btn_report = QPushButton("报告")
        for b in (self.btn_open_out, self.btn_report):
            b.setEnabled(False)
            b.setFixedWidth(112)
        foot.addWidget(self.summary_label)
        foot.addStretch(1)
        foot.addWidget(self.btn_open_out)
        foot.addWidget(self.btn_report)
        box.addLayout(foot)

        self.btn_stop.clicked.connect(self._stop)
        self.btn_open_out.clicked.connect(self._open_out_dir)
        self.btn_report.clicked.connect(self._open_report)
        return card

    # ------------------------------------------------------------ 输入与扫描
    def _make_cfg(self) -> Config:
        cfg = dataclasses.replace(self._cfg)
        out = self.out_edit.text().strip()
        cfg.out_dir = Path(out).expanduser() if out else self._cfg.out_dir
        if not cfg.out_dir.is_absolute():
            cfg.out_dir = (Path.cwd() / cfg.out_dir).resolve()
        cfg.qc_enabled = True  # 质检常开：数字是这个工具的价值，不给「手滑关掉」的机会
        cfg.workers = 1  # 真正的并行度在 _start 里按规模自动决定
        return cfg

    def set_sources(self, srcs) -> None:
        """设置输入：一个文件夹，或若干个具体文件。

        这是唯一的入口——按钮、测试、将来的拖放都走这里，
        避免「界面显示的输入」和「真正拿去规划的输入」变成两份状态。
        """
        self._sources = [Path(p).resolve() for p in srcs]
        self.src_edit.setText(self._describe())
        self.src_edit.setToolTip("\n".join(str(p) for p in self._sources))
        if self._sources and not self.out_edit.text().strip() and not self._out_configured:
            first = self._sources[0]
            base = first if first.is_dir() else first.parent
            self.out_edit.setText(str(base.parent / "out"))
        self._sync_recursive()
        self._rescan()

    def _describe(self) -> str:
        if not self._sources:
            return ""
        if len(self._sources) == 1:
            return str(self._sources[0])
        if len(self._sources) <= 3:
            return "、".join(p.name for p in self._sources)
        return f"{len(self._sources)} 个文件"

    def _sync_recursive(self) -> None:
        """「包含子文件夹」只对文件夹输入有意义；选的是具体文件时它一定是灰的。"""
        self.chk_recursive.setEnabled(any(p.is_dir() for p in self._sources))

    def _single_folder(self) -> Path | None:
        if len(self._sources) == 1 and self._sources[0].is_dir():
            return self._sources[0].resolve()
        return None

    def _pick_files(self) -> None:
        start = str(self._last_dir or Path.home())
        files, _ = QFileDialog.getOpenFileNames(self, "选择要转换的文件", start, FILTER_ALL)
        if not files:
            return
        self._last_dir = Path(files[0]).parent
        self.set_sources([Path(f) for f in files])

    def _pick_dir(self) -> None:
        start = str(self._last_dir or Path.home())
        chosen = QFileDialog.getExistingDirectory(self, "选择要转换的文件夹", start)
        if not chosen:
            return
        self._last_dir = Path(chosen)
        self.set_sources([Path(chosen)])

    def _pick_out(self) -> None:
        start = self.out_edit.text().strip() or str(self._last_dir or Path.home())
        chosen = QFileDialog.getExistingDirectory(self, "选择输出文件夹", start)
        if chosen:
            self.out_edit.setText(chosen)

    def _rescan(self) -> None:
        if self._is_running():
            return
        if not self._sources:
            self._plan = None
            self.model.clear()
            self.stat_label.setText("")
            self._sync_run_buttons()
            return
        cfg = self._make_cfg()
        src_dir = self._single_folder()
        # 先挡这一条：`expand` 会把 out_dir 从扫描范围里排除，输出=源时结果恒为 0 个文件，
        # 界面只会显示「没有可转换的文件」——用户根本猜不到是自己选了同一个目录。
        if src_dir is not None and cfg.out_dir.resolve() == src_dir:
            self._plan = None
            self.model.clear()
            self.stat_label.setText("输出目录不能是源文件夹本身")
            self._sync_run_buttons()
            return
        # 大目录扫描是这里最慢的一步（2000 个文件的树约 0.2 s，旧实现 10 s+），
        # 至少要让用户看见「在干活」，而不是界面静默卡住。
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            plan = session.build_plan(
                self._sources,
                cfg,
                docx=True,
                pdf=True,
                recursive=self.chk_recursive.isChecked(),
            )
        except Exception as exc:  # 扫描失败不该弹 traceback：状态行说清楚就够
            log.exception("扫描失败")
            self._plan = None
            self.model.clear()
            self.stat_label.setText(f"扫描失败：{exc}")
            self._sync_run_buttons()
            return
        finally:
            QApplication.restoreOverrideCursor()

        self._plan = plan
        self.model.set_plan(plan)
        self.progress.setRange(0, max(1, plan.total))
        self.progress.setValue(0)
        self.progress_label.setText(f"0 / {plan.total}")
        self.summary_label.setText("")
        self.stat_label.setText(self._stat_text(plan))
        self._sync_run_buttons()

    @staticmethod
    def _stat_text(plan: Plan) -> str:
        if plan.total == 0:
            return "没有可转换的文件"
        parts = []
        if plan.docx_count:
            parts.append(f"DOCX {plan.docx_count}")
        if plan.pdf_count:
            parts.append(f"PDF {plan.pdf_count}")
        text = " · ".join(parts)
        if plan.skipped:
            text += f" · 跳过 {len(plan.skipped)}"
        return text

    def _sync_run_buttons(self, running: bool | None = None) -> None:
        """两个方向按钮各自按「这一方向有几个文件」启停。

        计数取自**全量扫描**（`self._plan`），不是正在跑的那份计划——
        否则跑完 DOCX→PDF 后 PDF 按钮会被误判成「没有文件」而变灰。

        `running` 要能显式传入：`_on_finished` 里 `_set_running(False)` 被执行时
        线程还没真退出（`quit()` 在下一行），此时若去查 `isRunning()` 会拿到 True，
        两个按钮就会被误判成「还在跑」而全灰——实测跑完一次后按钮再也点不动。
        """
        plan = self._plan
        if running is None:
            running = self._is_running()
        docx_n = plan.docx_count if plan else 0
        pdf_n = plan.pdf_count if plan else 0
        self.btn_docx.setEnabled(not running and docx_n > 0)
        self.btn_pdf.setEnabled(not running and pdf_n > 0)

    # ------------------------------------------------------------ 运行
    def _is_running(self) -> bool:
        return self._thread is not None and self._thread.isRunning()

    @staticmethod
    def _auto_workers(plan: Plan) -> int:
        """并行度不给用户选，按规模自动判断（ADR-017）。

        只有 DOCX→PDF 才吃 Word；每个 worker 都要多付一次 Word 冷启动（约 3 s），
        所以文件少时多进程只会更慢。实测基准见 `notes/m4-acceptance-2026-12-10.md`。
        """
        n = plan.docx_count
        cores = os.cpu_count() or 4
        if n < 8 or cores < 8:
            return 1
        if n < 40:
            return 2
        return min(3, max(2, cores // 4))

    def _start(self, kind: JobKind) -> None:
        if self._is_running() or self._plan is None:
            return
        # 输出目录刚改完还没到去抖时间：先把待跑的扫描冲掉，否则会用旧 dst 落盘
        if self._scan_timer.isActive():
            self._scan_timer.stop()
            self._rescan()
            if self._plan is None:
                return
        docx = kind is JobKind.DOCX2PDF
        cfg = self._make_cfg()
        src_dir = self._single_folder()
        if src_dir is not None and cfg.out_dir.resolve() == src_dir:
            # 产物和源文件混在一起，下次扫描会把产物当成新输入
            self._warn(
                "输出目录不能是源文件夹本身",
                f"{src_dir}\n\n产物会和源文件混在一起，下次扫描还会把产物当成新的输入。请换一个输出目录。",
            )
            return
        try:
            cfg.out_dir.mkdir(parents=True, exist_ok=True)
        except Exception as exc:  # noqa: BLE001
            self._warn("无法创建输出文件夹", f"{cfg.out_dir}\n{exc}")
            return

        # 复用扫描结果，只按方向过滤——启动时再扫一遍盘，既慢又可能和界面上那张表不一致。
        # 反方向的输入不是「错误」，只是这一轮不处理，`only()` 会把它们连同跳过项一起去掉。
        plan = self._plan.only(kind)
        if plan.total == 0:
            self.stat_label.setText("没有可转换的文件")
            return

        cfg.workers = self._auto_workers(plan)

        self.model.set_plan(plan)
        self.progress.setRange(0, max(1, plan.total))
        self.progress.setValue(0)
        self.progress_label.setText(f"0 / {plan.total}")
        self.summary_label.setText("正在转换…")
        self.result_header.hint.setText("引擎：准备中…" if docx else "引擎：pdf2docx")
        self.btn_report.setEnabled(False)
        self.btn_open_out.setEnabled(False)

        self._worker = RunWorker(plan, cfg)
        self._thread = QThread(self)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.result.connect(self._on_result)
        self._worker.engine.connect(self._on_engine)
        self._worker.finished.connect(self._on_finished)
        self._worker.failed.connect(self._on_failed)
        self._thread.finished.connect(self._on_thread_finished)
        self._set_running(True)
        self._thread.start()

    def _stop(self) -> None:
        if not self._is_running() or self._worker is None:
            return
        self.btn_stop.setEnabled(False)
        self.btn_stop.setText("停止中…")
        self.summary_label.setText("正在停止：当前文件完成后不再开始下一个")
        self._worker.request_stop()

    def _set_running(self, running: bool) -> None:
        # 运行时只留一个按钮：两个方向键一起藏起来，停止键在进度条旁边。
        # 同时存在会让人犹豫「到底该点哪个」，而此刻只有一个是对的。
        self.btn_docx.setVisible(not running)
        self.btn_pdf.setVisible(not running)
        self.btn_stop.setVisible(running)
        self.btn_stop.setEnabled(running)
        self.btn_stop.setText("停止")
        for w in (self.btn_files, self.btn_dir, self.btn_out, self.out_edit):
            w.setEnabled(not running)
        if running:
            self.chk_recursive.setEnabled(False)
        else:
            self._sync_recursive()
            self._sync_run_buttons(running=False)

    # ------------------------------------------------------------ 回调
    def _on_result(self, result: JobResult) -> None:
        self.model.update(result)
        c = self.model.counts()
        self.progress.setValue(c["done"])
        self.progress_label.setText(f"{c['done']} / {c['total']}")
        # 失败时把表格滚到那一行：批量里最需要「马上看到坏事」
        if result.status is Status.FAILED:
            row = self.model.row_of(result.job.src)
            if row is not None:
                self.table.scrollTo(self.model.index(row, 0))

    def _on_engine(self, kind: str) -> None:
        name = {"word": "Word", "wps": "WPS"}.get(kind, kind)
        # 降级必须说出来（质量门禁），但只用一个括号词——长解释留给报告与双击详情
        merged = "（降级）" if kind != "word" else ""
        self.result_header.hint.setText(f"引擎：{name}{merged}")

    def _on_finished(self, payload: dict) -> None:
        c = self.model.counts()
        elapsed = payload.get("elapsed") or 0.0
        if payload.get("stopped"):
            parts = [f"成功 {c['ok']}"]
            for key, name in (("failed", "失败"), ("cancelled", "取消"), ("skipped", "跳过")):
                if c[key]:
                    parts.append(f"{name} {c[key]}")
            text = "已停止 · " + " · ".join(parts)
        elif c["failed"] == 0 and c["skipped"] == 0 and c["cancelled"] == 0:
            text = f"{c['ok']} 个全部成功"
        else:
            parts = [f"成功 {c['ok']}"]
            for key, name in (("failed", "失败"), ("skipped", "跳过")):
                if c[key]:
                    parts.append(f"{name} {c[key]}")
            text = " · ".join(parts)
        text += f" · 用时 {elapsed:.1f}s"
        if c["warned"]:
            text += f" · 警告 {c['warned']}"
        self.summary_label.setText(text)
        self.progress.setValue(c["done"])
        self._report_json = Path(payload["json"]) if payload.get("json") else None
        self.btn_report.setEnabled(self._report_json is not None)
        self.btn_open_out.setEnabled(True)
        self._set_running(False)
        if self._thread is not None:
            self._thread.quit()

    def _on_failed(self, message: str) -> None:
        # T5.5：整批异常只落在状态行，绝不弹 traceback 窗口
        log.error("批处理异常：%s", message)
        self.summary_label.setText(f"出错了：{message[:120]}")
        self._set_running(False)
        if self._thread is not None:
            self._thread.quit()

    def _on_thread_finished(self) -> None:
        if self._worker is not None:
            self._worker.deleteLater()
        if self._thread is not None:
            self._thread.deleteLater()
        self._worker = None
        self._thread = None
        # **不要在这里 _rescan()**：那会用 `set_plan` 重置表格，把刚跑出来的结果全清掉
        # （实测：引擎已显示 Word、产物也生成了，界面上却全是「等待」）。
        # 输入控件的恢复已经由 `_set_running(False)` 完成；用户真改了目录/模式才该重扫。

    # ------------------------------------------------------------ 结果操作
    def _open_row(self, index) -> None:
        res = self.model.result_at(index.row())
        job = self.model.job_at(index.row())
        if job is None:
            return
        if res is None:
            self._info("还在等待", f"{job.display}\n\n这一份还没轮到。")
            return
        if res.status is Status.OK:
            if job.dst.is_file():
                try:
                    os.startfile(str(job.dst))  # noqa: S606  Windows 打开文件的唯一正路
                except OSError as exc:
                    self._warn("打不开产物", f"{job.dst}\n{exc}")
            else:
                self._warn("产物不见了", f"{job.dst}\n可能已被移动或删除。")
            return
        self._show_detail(res, job)

    def _show_detail(self, res: JobResult, job) -> None:
        lines = [f"文件：{job.display}", f"源：{job.src}", f"产物：{job.dst}", ""]
        if res.status is Status.FAILED:
            lines += [
                f"阶段：{res.error_stage}",
                f"类型：{res.error_type}",
                f"原因：{res.error_message}",
            ]
            if res.error_code:
                lines.append(f"HRESULT：0x{res.error_code:08X}")
        else:
            lines += [f"原因：{res.reason}", f"说明：{res.error_message or ''}"]
        if res.warnings:
            lines += ["", "警告：" + "; ".join(res.warnings)]
        self._info("详细信息", "\n".join(lines))

    def _open_out_dir(self) -> None:
        out = self._make_cfg().out_dir
        if out.is_dir():
            os.startfile(str(out))  # noqa: S606
        else:
            self._warn("输出目录不存在", str(out))

    def _open_report(self) -> None:
        if self._report_json and self._report_json.is_file():
            os.startfile(str(self._report_json.parent))  # noqa: S606
        else:
            self._warn("还没有报告", "转换跑完后才会生成 _report.json。")

    # ------------------------------------------------------------ 小工具
    def _info(self, title: str, text: str) -> None:
        box = QMessageBox(self)
        box.setWindowTitle(title)
        box.setText(text)
        box.setStyleSheet(_dialog_style())
        box.exec()

    def _warn(self, title: str, text: str) -> None:
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle(title)
        box.setText(text)
        box.setStyleSheet(_dialog_style())
        box.exec()

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        if self._is_running() and self._worker is not None:
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Icon.Question)
            box.setWindowTitle("还在转换")
            box.setText("有文件正在转换，现在退出会中断当前这一份。")
            box.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            box.setDefaultButton(QMessageBox.StandardButton.No)
            box.setStyleSheet(_dialog_style())
            if box.exec() != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            self._worker.request_stop()
            if self._thread is not None:
                # 必须等它真退：线程还在跑就把 QThread 销毁，Qt 会抛
                # "QThread: Destroyed while thread is still running"，进程可能带着孤儿 Word 退出。
                self._thread.quit()
                if not self._thread.wait(8000):
                    # 已经等了 8 s 还没退，说明卡在 COM 调用里。此时**不能**让它作为窗口的
                    # 子对象被析构（Qt 会 abort）。摘掉父子关系 + 模块级强引用，交给进程退出回收。
                    self._thread.setParent(None)
                    _ORPHANED_THREADS.append(self._thread)
                    log.warning("退出等待超时，线程未在 8s 内结束，已摘除父子关系")
            self._thread = None
        event.accept()

    def showEvent(self, event) -> None:  # noqa: N802
        super().showEvent(event)
        self.title_bar.sync_state()

    def keyPressEvent(self, event) -> None:  # noqa: N802
        if event.key() == Qt.Key.Key_Escape:
            self.close()
            return
        super().keyPressEvent(event)
