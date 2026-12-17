"""GUI 行为测试（T5.1–T5.5），离屏运行。

**测什么不测什么**：这里只测「界面逻辑」——扫描结果、原地刷新、双击动作、异常不外抛。
不测真实转换（那是 `test_e2e_word.py` 的事），也不测像素（材质与排版靠截图留档，
见 `notes/m5-*`，用断言描述外观只会得到一堆脆弱且无意义的数字）。
"""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import time
from pathlib import Path

import pytest

pytest.importorskip("PySide6")

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication

from docconv.gui.model import ResultsModel
from docconv.models import Job, JobKind, JobResult, Stage, Status


@pytest.fixture(scope="module")
def app() -> QApplication:
    inst = QApplication.instance() or QApplication([])
    yield inst


@pytest.fixture
def window(app, tmp_path: Path):
    from docconv.gui.window import MainWindow

    win = MainWindow()
    win.out_edit.setText(str(tmp_path.parent / "out"))
    win.resize(1100, 760)
    yield win
    win.close()
    win.deleteLater()
    app.processEvents()


def _make_inputs(folder: Path, docx: int = 3, pdf: int = 2) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    for i in range(docx):
        (folder / f"a{i}.docx").write_bytes(b"x")
    for i in range(pdf):
        (folder / f"p{i}.pdf").write_bytes(b"x")


def test_scan_fills_model_and_counts(window, tmp_path: Path) -> None:
    """T5.1：选目录后立刻知道有多少份，表格按任务铺开（不是等跑完才出现）。"""
    _make_inputs(tmp_path / "in", docx=3, pdf=2)
    window.set_sources([tmp_path / "in"])

    assert window.model.rowCount() == 5
    assert "DOCX 3" in window.stat_label.text() and "PDF 2" in window.stat_label.text()
    # 两个方向都有文件，两个按钮都该亮
    assert window.btn_docx.isEnabled() and window.btn_pdf.isEnabled()
    # 尚未开跑：全部是 pending，没有任何结果
    assert window.model.counts()["done"] == 0
    assert window.model.counts()["pending"] == 5


def test_skip_items_are_counted_not_hidden(window, tmp_path: Path) -> None:
    """不可转换的文件要进表（带原因），不能被静默丢掉。"""
    _make_inputs(tmp_path / "in", docx=1, pdf=1)
    (tmp_path / "in" / "old.doc").write_bytes(b"x")
    window.set_sources([tmp_path / "in"])

    assert window.model.rowCount() == 3
    assert "跳过 1" in window.stat_label.text()


def test_multi_file_selection(window, tmp_path: Path) -> None:
    """点选具体文件（多选）：不做目录扫描，只处理被点名的那些。"""
    _make_inputs(tmp_path / "a", docx=2, pdf=0)
    _make_inputs(tmp_path / "b", docx=1, pdf=1)
    picked = [
        tmp_path / "a" / "a0.docx",
        tmp_path / "a" / "a1.docx",
        tmp_path / "b" / "p0.pdf",
    ]
    window.set_sources(picked)

    assert window.model.rowCount() == 3
    assert "DOCX 2" in window.stat_label.text() and "PDF 1" in window.stat_label.text()
    # 选的是文件时「包含子文件夹」没有意义，必须是灰的
    assert not window.chk_recursive.isEnabled()


def test_direction_buttons_follow_available_files(window, tmp_path: Path) -> None:
    """只有一个方向的输入时，另一个方向的按钮应当是灰的（点了也不该发生任何事）。"""
    _make_inputs(tmp_path / "only_pdf", docx=0, pdf=2)
    window.set_sources([tmp_path / "only_pdf"])

    assert window.btn_pdf.isEnabled()
    assert not window.btn_docx.isEnabled()


def test_output_equal_source_is_rejected(window, tmp_path: Path) -> None:
    """T5.1：输出目录不能就是源目录。"""
    _make_inputs(tmp_path / "in", docx=1, pdf=0)
    window.out_edit.setText(str(tmp_path / "in"))
    window.set_sources([tmp_path / "in"])

    # 扫描阶段就该说清楚，而不是显示「没有可转换的文件」让人猜
    assert "不能是源文件夹本身" in window.stat_label.text()
    assert not window.btn_docx.isEnabled()

    # _plan 已被置空，点方向键不会启动任何任务
    window._start(JobKind.DOCX2PDF)
    assert not window._is_running()


def test_result_updates_row_in_place(window, tmp_path: Path) -> None:
    """结果必须原地刷新（顺序稳定），不能追加成新行。"""
    _make_inputs(tmp_path / "in", docx=2, pdf=0)
    window.set_sources([tmp_path / "in"])
    before = window.model.rowCount()

    job = window.model.job_at(1)
    assert job is not None
    window.model.update(
        JobResult(job=job, status=Status.OK, engine_used="word", duration_s=1.2,
                  metrics={"pages_pdf": 1, "pages_src": 1, "pages_match": True, "text_ratio": 1.0})
    )

    assert window.model.rowCount() == before
    idx = window.model.index(1, 0)
    assert window.model.data(idx, Qt.ItemDataRole.UserRole) == "ok"
    assert window.model.counts()["done"] == 1


def test_double_click_opens_output(window, tmp_path: Path, monkeypatch) -> None:
    """T5.3：双击成功项打开产物。"""
    _make_inputs(tmp_path / "in", docx=1, pdf=0)
    window.set_sources([tmp_path / "in"])
    job = window.model.job_at(0)
    assert job is not None

    job.dst.parent.mkdir(parents=True, exist_ok=True)
    job.dst.write_bytes(b"%PDF-1.4 stub")
    window.model.update(JobResult(job=job, status=Status.OK))

    opened: list[str] = []
    monkeypatch.setattr(os, "startfile", lambda p, *a, **k: opened.append(p), raising=False)

    window._open_row(window.model.index(0, 0))
    assert opened == [str(job.dst)]


def test_double_click_failed_shows_detail(window, tmp_path: Path, monkeypatch) -> None:
    """T5.3：双击失败项显示完整错误，而不是尝试打开不存在的文件。"""
    _make_inputs(tmp_path / "in", docx=1, pdf=0)
    window.set_sources([tmp_path / "in"])
    job = window.model.job_at(0)
    assert job is not None

    failed = JobResult(job=job, status=Status.FAILED, engine_used="word")
    failed.fail(Stage.OPEN, RuntimeError("文件可能已经损坏"))
    window.model.update(failed)

    shown: list[tuple[str, str]] = []
    monkeypatch.setattr(window, "_info", lambda t, m: shown.append((t, m)))
    opened: list[str] = []
    monkeypatch.setattr(os, "startfile", lambda p, *a, **k: opened.append(p), raising=False)

    window._open_row(window.model.index(0, 0))
    assert not opened
    assert shown and "open" in shown[0][1] and "文件可能已经损坏" in shown[0][1]


def test_batch_level_failure_stays_in_ui(window, tmp_path: Path, monkeypatch) -> None:
    """T5.5：整批异常只落到状态行，不弹 traceback。"""
    _make_inputs(tmp_path / "in", docx=1, pdf=0)
    window.set_sources([tmp_path / "in"])

    window._on_failed("RuntimeError: 引擎起不来")
    assert "出错了" in window.summary_label.text()
    assert "引擎起不来" in window.summary_label.text()
    # 错误不能只体现在这里——引擎起不来时必须能重试，所以方向键要回到可用
    assert window.btn_docx.isEnabled()


def test_running_state_hides_direction_buttons(window, tmp_path: Path) -> None:
    """运行时只留一个「停止」，两个方向键一起藏起来。"""
    _make_inputs(tmp_path / "in", docx=1, pdf=1)
    window.set_sources([tmp_path / "in"])

    # 用 isHidden 而不是 isVisible：窗口在离屏测试里没 show()，isVisible 恒为 False
    window._set_running(True)
    assert window.btn_docx.isHidden() and window.btn_pdf.isHidden()
    assert not window.btn_stop.isHidden()
    window._set_running(False)
    assert not window.btn_docx.isHidden() and not window.btn_pdf.isHidden()
    assert window.btn_stop.isHidden()


def test_model_never_loses_a_result_on_unknown_job() -> None:
    """兜底：结果里出现计划外的任务时也不能静默丢（并行/取消路径会走到）。"""
    model = ResultsModel()
    job = Job(src=Path("C:/x/a.pdf").resolve(), dst=Path("C:/y/a.docx").resolve(),
              kind=JobKind.PDF2DOCX)
    model.update(JobResult(job=job, status=Status.OK))
    assert model.rowCount() == 1
    assert model.result_at(0) is not None


# ---------------------------------------------------------------- 配置（design.md §6）
def test_broken_config_still_opens_window(app, tmp_path: Path, monkeypatch) -> None:
    """配置写错也不能让界面打不开：pythonw 没有控制台，崩了就只剩「双击没反应」。"""
    (tmp_path / "config.toml").write_text("[bogus]\nx = 1\n", encoding="utf-8")
    monkeypatch.chdir(tmp_path)

    from docconv.gui.window import MainWindow

    win = MainWindow()
    try:
        assert "未生效" in win.summary_label.text()
        assert win._cfg.text_min == 0.995, "必须退回内置默认值"
    finally:
        win.close()
        win.deleteLater()
        app.processEvents()


def test_configured_out_dir_is_honoured(app, tmp_path: Path, monkeypatch) -> None:
    """`[output] dir` 在界面里也要生效，不能被「源旁建 out」的默认值盖掉。"""
    (tmp_path / "config.toml").write_text('[output]\ndir = "cfg_out"\n', encoding="utf-8")
    (tmp_path / "in").mkdir()
    (tmp_path / "in" / "a.docx").write_bytes(b"x")
    monkeypatch.chdir(tmp_path)

    from docconv.gui.window import MainWindow

    win = MainWindow()
    try:
        win.set_sources([tmp_path / "in"])
        assert win.out_edit.text() == "", "配置已给出默认输出目录，不该再按源目录推算"
        assert win._make_cfg().out_dir == (tmp_path / "cfg_out").resolve()
    finally:
        win.close()
        win.deleteLater()
        app.processEvents()


# ---------------------------------------------------------------- 计数与行定位（P2）
def _job(tmp_path: Path, name: str) -> Job:
    return Job(
        src=(tmp_path / name).resolve(),
        dst=(tmp_path / "out" / f"{Path(name).stem}.pdf").resolve(),
        kind=JobKind.DOCX2PDF,
    )


def test_counts_are_incremental_and_survive_overwrite(tmp_path: Path) -> None:
    """同一行被覆盖（引擎重启后重跑）时不能重复计数——全量重算改成增量时最容易错在这。"""
    model = ResultsModel()
    job = _job(tmp_path, "a.docx")

    model.update(JobResult(job=job, status=Status.OK, duration_s=0.5))
    c = model.counts()
    assert (c["total"], c["done"], c["ok"], c["pending"]) == (1, 1, 1, 0)
    assert model.row_of(job.src) == 0

    failed = JobResult(job=job, status=Status.FAILED)
    failed.fail(Stage.OPEN, RuntimeError("坏了"))
    model.update(failed)

    c = model.counts()
    assert (c["done"], c["ok"], c["failed"]) == (1, 0, 1), "覆盖旧结论时要把旧计数扣掉"


def test_counts_split_cancelled_from_skipped(tmp_path: Path) -> None:
    """「取消」不是「跳过」：前者是用户叫停，后者是文件本身不可处理。"""
    model = ResultsModel()
    job = _job(tmp_path, "a.docx")

    model.update(JobResult(job=job, status=Status.SKIPPED, reason="cancelled"))
    c = model.counts()
    assert (c["cancelled"], c["skipped"]) == (1, 0)

    model.update(JobResult(job=job, status=Status.SKIPPED, reason="empty_file"))
    c = model.counts()
    assert (c["cancelled"], c["skipped"]) == (0, 1), "覆盖后旧结论必须撤销"


def test_set_plan_counts_preskipped_rows(window, tmp_path: Path) -> None:
    """计划里本来就有跳过项（0 字节、旧格式），计数要从 `set_plan` 起就是对的。"""
    _make_inputs(tmp_path / "in", docx=2, pdf=0)
    (tmp_path / "in" / "empty.docx").write_bytes(b"")
    (tmp_path / "in" / "old.doc").write_bytes(b"x")
    window.set_sources([tmp_path / "in"])

    c = window.model.counts()
    assert c["total"] == 4 and c["pending"] == 2
    assert (c["skipped"], c["cancelled"]) == (2, 0)


# ---------------------------------------------------------------- 启动复用扫描结果（P2）
def _wait_idle(app, window, timeout: float = 10.0) -> None:
    """把后台线程跑完并收掉 QThread（否则 fixture 关闭窗口会弹「还在转换」）。"""
    end = time.monotonic() + timeout
    while time.monotonic() < end and window._thread is not None:
        app.processEvents()
        time.sleep(0.01)
    assert window._thread is None, "后台线程未在超时内结束"


def _stub_execution(monkeypatch, tmp_path: Path) -> None:
    """把真实转换换成立即返回：这两条用例测的是「计划从哪来」，不是 Word。"""
    from docconv import session as sess

    monkeypatch.setattr(sess, "execute", lambda *a, **k: [])
    monkeypatch.setattr(
        sess,
        "finalize",
        lambda *a, **k: (tmp_path / "r.json", tmp_path / "r.csv", {"total": 0}),
    )


def test_start_reuses_the_scanned_plan(app, window, tmp_path: Path, monkeypatch) -> None:
    """启动时不该再扫一遍盘：界面那张表就是执行的那份计划，两边不可能不一致。"""
    from docconv import session as sess

    calls: list[int] = []
    real_build = sess.build_plan
    monkeypatch.setattr(
        sess, "build_plan", lambda *a, **k: (calls.append(1), real_build(*a, **k))[1]
    )

    _make_inputs(tmp_path / "in", docx=2, pdf=1)
    window.out_edit.setText(str(tmp_path / "out"))
    window.set_sources([tmp_path / "in"])  # 同步扫描一次
    window._scan_timer.stop()  # 输入框赋值留下的去抖任务，先取消掉
    scanned = len(calls)

    _stub_execution(monkeypatch, tmp_path)
    window._start(JobKind.DOCX2PDF)

    assert len(calls) == scanned, "启动时又扫描了一次"
    assert window._worker is not None
    assert {j.kind for j in window._worker._plan.jobs} == {JobKind.DOCX2PDF}
    _wait_idle(app, window)


def test_start_flushes_pending_rescan_after_out_dir_change(
    app, window, tmp_path: Path, monkeypatch
) -> None:
    """改了输出目录立刻点启动：必须先把待跑的扫描冲掉，否则产物会写回旧目录。"""
    _make_inputs(tmp_path / "in", docx=1, pdf=0)
    window.set_sources([tmp_path / "in"])
    window._scan_timer.stop()

    new_out = tmp_path / "out2"
    window.out_edit.setText(str(new_out))  # 只触发去抖，还没重扫
    assert window._scan_timer.isActive()

    _stub_execution(monkeypatch, tmp_path)
    window._start(JobKind.DOCX2PDF)

    assert window._worker is not None
    assert all(j.dst.parent == new_out for j in window._worker._plan.jobs)
    _wait_idle(app, window)


# ---------------------------------------------------------------- 表格模型契约
def _ok_with_metrics(tmp_path: Path) -> tuple[ResultsModel, Job]:
    model = ResultsModel()
    job = _job(tmp_path, "a.docx")
    model.update(
        JobResult(
            job=job,
            status=Status.OK,
            engine_used="word",
            duration_s=1.26,
            metrics={
                "pages_pdf": 2,
                "pages_src": 2,
                "pages_match": True,
                "table_count_src": 3,
                "table_count_pdf": 3,
                "table_shape_gate": True,
                "text_ratio": 0.9993,
            },
        )
    )
    return model, job


def test_model_exposes_result_and_status_roles(tmp_path: Path) -> None:
    from docconv.gui.model import RESULT_ROLE

    model, job = _ok_with_metrics(tmp_path)

    status_idx = model.index(0, 0)
    assert model.data(status_idx, Qt.ItemDataRole.UserRole) == "ok"
    assert model.data(status_idx, RESULT_ROLE) is not None
    assert model.job_at(0) is job
    assert model.result_at(0) is not None


def test_model_columns_use_the_shared_view_rules(tmp_path: Path) -> None:
    """列文本必须与 CLI 同源（`view.py`），否则同一份结果两处显示不同。"""
    model, _ = _ok_with_metrics(tmp_path)

    def cell(col: int) -> str:
        return model.data(model.index(0, col), Qt.ItemDataRole.DisplayRole)

    assert cell(1) == "a.docx"
    assert cell(2) == "2/2"
    assert cell(3) == "99.9%"
    assert cell(4) == "3/3"
    assert cell(5) == "1.3s"


def test_model_cancelled_status_is_not_skipped(tmp_path: Path) -> None:
    """「取消」与「跳过」在界面上必须能区分（一枚黄点 vs 灰点会误导排查方向）。"""
    model = ResultsModel()
    job = _job(tmp_path, "a.docx")
    model.update(JobResult(job=job, status=Status.SKIPPED, reason="cancelled"))
    assert model.data(model.index(0, 0), Qt.ItemDataRole.UserRole) == "cancelled"

    model.update(JobResult(job=job, status=Status.SKIPPED, reason="empty_file"))
    assert model.data(model.index(0, 0), Qt.ItemDataRole.UserRole) == "skipped"


def test_pending_row_shows_only_name_and_status(tmp_path: Path) -> None:
    """还没轮到的行整行留白：一屏 11 个「-」纯属噪音。"""
    model = ResultsModel()
    model.set_plan(_plan_for(tmp_path, ["a.docx"]))
    assert model.data(model.index(0, 0), Qt.ItemDataRole.UserRole) == "pending"
    for col in (2, 3, 4, 5, 6):
        assert model.data(model.index(0, col), Qt.ItemDataRole.DisplayRole) == ""
    assert model.data(model.index(0, 1), Qt.ItemDataRole.DisplayRole) == "a.docx"


def _plan_for(tmp_path: Path, names: list[str]):
    from docconv.session import Plan

    return Plan(jobs=[_job(tmp_path, n) for n in names], skipped=[])


def test_note_uses_short_labels_and_passes_unknown_codes(tmp_path: Path) -> None:
    """备注列只放两三个字的标签；没登记过的码原样显示（不能悄悄吞掉）。"""
    from docconv.gui.model import ResultsModel as Model

    failed = JobResult(job=_job(tmp_path, "a.docx"), status=Status.FAILED)
    failed.fail(Stage.OPEN, RuntimeError("坏了"))
    assert Model._note(failed) == "打不开"

    skipped = JobResult(job=_job(tmp_path, "b.docx"), status=Status.SKIPPED, reason="legacy_doc")
    assert Model._note(skipped) == "旧格式"

    warned = JobResult(job=_job(tmp_path, "c.docx"), status=Status.OK)
    warned.add_warning("missing_font: 宋体")
    warned.add_warning("some_new_code: x")
    note = Model._note(warned)
    assert "缺字体" in note and "some_new_code" in note


def test_tooltip_carries_paths_metrics_and_hresult(tmp_path: Path) -> None:
    model = ResultsModel()
    job = _job(tmp_path, "a.docx")
    failed = JobResult(job=job, status=Status.FAILED, engine_used="word")
    failed.fail(Stage.OPEN, RuntimeError("文件可能已经损坏"))
    failed.error_code = 0x800706BA
    failed.add_warning("pages_mismatch")
    model.update(failed)

    tip = model.data(model.index(0, 0), Qt.ItemDataRole.ToolTipRole)
    assert str(job.src) in tip and str(job.dst) in tip
    assert "0x800706BA" in tip
    assert "pages_mismatch" in tip
    assert "文件可能已经损坏" in tip


# ---------------------------------------------------------------- 关窗时的线程安全
def test_close_with_stuck_thread_detaches_it(app, window, monkeypatch) -> None:
    """关窗时线程卡在 COM 调用里：必须摘掉父子关系，绝不能让它随窗口一起被销毁。

    QThread 以窗口为 parent，窗口析构会连带销毁 C++ 对象；销毁一个仍在运行的线程，
    Qt 直接 abort（"QThread: Destroyed while thread is still running"），
    进程还可能带着孤儿 Word 退出。回归用例：此前超时分支只打日志、随后把引用置空，
    线程仍是窗口的子对象——等于把崩溃留给退出瞬间。
    """
    import types

    from PySide6.QtWidgets import QMessageBox

    from docconv.gui import window as window_module

    class _StuckThread:
        def __init__(self) -> None:
            self.quit_called = False
            self.detached = False

        def isRunning(self) -> bool:  # noqa: N802
            return True

        def quit(self) -> None:
            self.quit_called = True

        def wait(self, _ms: int) -> bool:
            return False  # 模拟 8 s 内没退出来

        def setParent(self, parent) -> None:  # noqa: N802
            self.detached = parent is None

    class _Event:
        def __init__(self) -> None:
            self.accepted = False
            self.ignored = False

        def accept(self) -> None:
            self.accepted = True

        def ignore(self) -> None:
            self.ignored = True

    stuck = _StuckThread()
    window._thread = stuck
    window._worker = types.SimpleNamespace(request_stop=lambda: None)
    # 用户确认「仍然退出」
    monkeypatch.setattr(QMessageBox, "exec", lambda self: QMessageBox.StandardButton.Yes)

    event = _Event()
    window.closeEvent(event)

    assert stuck.quit_called, "先请求线程退出"
    assert stuck.detached, "超时后必须脱离窗口父子关系，否则退出时可能崩溃"
    assert stuck in window_module._ORPHANED_THREADS, "必须留强引用，避免被 GC 后销毁"
    assert event.accepted and not event.ignored

    window_module._ORPHANED_THREADS.remove(stuck)  # 别把假对象留在模块级列表里
