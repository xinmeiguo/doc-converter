"""无边框窗口交互（T5.7）：边缘命中、光标映射、最大化时去掉阴影留白。

拖动与缩放本身由 `startSystemMove` / `startSystemResize` 交给系统，无法在离屏环境里
模拟出真实效果；能自动化的是**判定逻辑**——命中哪个边、给什么光标、最大化后留白是否归零。
真实拖动/缩放的表现靠 `notes/m5-*` 里的截图与手工记录。
"""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest  # noqa: E402

pytest.importorskip("PySide6")

from PySide6.QtCore import QPoint, Qt  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docconv.gui.frameless import EDGE, SHADOW, GlassWindow  # noqa: E402


@pytest.fixture(scope="module")
def app() -> QApplication:
    inst = QApplication.instance() or QApplication([])
    yield inst


@pytest.fixture
def win(app):
    w = GlassWindow()
    w.resize(600, 420)
    w.show()
    app.processEvents()
    yield w
    w.close()
    w.deleteLater()
    app.processEvents()


def _inner(w: GlassWindow):
    return w.rect().adjusted(w._margin, w._margin, -w._margin, -w._margin)


@pytest.mark.parametrize(
    ("fx", "fy", "expect"),
    [
        (0.0, 0.5, Qt.Edge.LeftEdge),
        (1.0, 0.5, Qt.Edge.RightEdge),
        (0.5, 0.0, Qt.Edge.TopEdge),
        (0.5, 1.0, Qt.Edge.BottomEdge),
    ],
)
def test_edges_hit_at_four_sides(win: GlassWindow, fx: float, fy: float, expect) -> None:
    r = _inner(win)
    x = int(r.left() + r.width() * fx)
    y = int(r.top() + r.height() * fy)
    # 贴边 2 px：必须命中（EDGE=6 的判定带宽）
    x = r.left() + 2 if fx == 0.0 else (r.right() - 2 if fx == 1.0 else x)
    y = r.top() + 2 if fy == 0.0 else (r.bottom() - 2 if fy == 1.0 else y)
    assert win._edges_at(QPoint(x, y)) & expect


def test_corners_hit_two_edges(win: GlassWindow) -> None:
    r = _inner(win)
    assert win._edges_at(QPoint(r.left() + 2, r.top() + 2)) == (
        Qt.Edge.LeftEdge | Qt.Edge.TopEdge
    )
    assert win._edges_at(QPoint(r.right() - 2, r.bottom() - 2)) == (
        Qt.Edge.RightEdge | Qt.Edge.BottomEdge
    )


def test_center_is_not_a_resize_zone(win: GlassWindow) -> None:
    r = _inner(win)
    assert win._edges_at(QPoint(r.center().x(), r.center().y())) == Qt.Edge(0)


def test_cursor_mapping() -> None:
    f = GlassWindow._cursor_for
    assert f(Qt.Edge.LeftEdge) == Qt.CursorShape.SizeHorCursor
    assert f(Qt.Edge.TopEdge) == Qt.CursorShape.SizeVerCursor
    assert f(Qt.Edge.LeftEdge | Qt.Edge.TopEdge) == Qt.CursorShape.SizeFDiagCursor
    assert f(Qt.Edge.RightEdge | Qt.Edge.TopEdge) == Qt.CursorShape.SizeBDiagCursor
    assert f(Qt.Edge(0)) == Qt.CursorShape.ArrowCursor


def test_maximized_drops_shadow_margin(win: GlassWindow) -> None:
    """最大化后必须把阴影留白归零，否则窗口比屏幕小一圈，看着像没最大化。"""
    assert win._margin == SHADOW
    win.toggle_maximized()
    assert win.isMaximized()
    assert win._margin == 0
    # 最大化状态不应再有缩放热区（否则会拖出奇怪的尺寸）
    r = win.rect()
    assert win._edges_at(QPoint(r.left() + 1, r.top() + 1)) == Qt.Edge(0)
    win.toggle_maximized()
    assert not win.isMaximized()
    assert win._margin == SHADOW


def test_minimum_size_respected(win: GlassWindow) -> None:
    win.resize(200, 120)
    assert win.width() >= 900 and win.height() >= 600


def test_edge_band_is_not_hairline(win: GlassWindow) -> None:
    """判定带宽要比 1 px 宽：Windows 上精确贴边比 macOS 难，1 px 等于没有。"""
    assert EDGE >= 4
