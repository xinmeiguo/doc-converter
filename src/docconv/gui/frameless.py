"""无边框深色窗口：自绘圆角底 + 柔和阴影 + 拖动/双击最大化/八向缩放（T5.7）。

**底色是不透明的**（ADR-016：glass 效果已取消）。仍然开 `WA_TranslucentBackground`，
但目的**不是**让桌面透出来，而是为了让窗口矩形的四个角与阴影留白区域合法透明——
不开它，Qt 会把整个矩形填成不透明黑，圆角就变成直角、阴影也没地方画。

**为什么自己画而不是用 QSS 圆角**：开了 `WA_TranslucentBackground` 之后，QSS 的背景会被
画到整个矩形上、把圆角填成直角。所以底色、阴影、高光一律在 `paintEvent` 里画，QSS 只负责控件。

**为什么用 `startSystemMove` / `startSystemResize` 而不是自己算 mouseMove**：前者把移动/缩放
交给 DWM，能直接获得 Aero Snap（拖到屏幕边缘吸附）、多显示器 DPI 切换、以及"拖出屏幕还原"；
自己算的版本这三样全都要重写，且必然在 150% 缩放下错位。
"""

from __future__ import annotations

import logging

from PySide6.QtCore import QEvent, QPointF, Qt
from PySide6.QtGui import QColor, QLinearGradient, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import QVBoxLayout, QWidget

from . import theme

log = logging.getLogger(__name__)

# 阴影留白：不影响内容，但窗口尺寸会比内容大一圈。16 px 是「看得见柔和、又不太占地方」的折中。
SHADOW = 16
# 边缘缩放判定宽度。比 macOS 的 4 px 宽，因为鼠标/触控板在 Windows 上更难精确贴边。
EDGE = 6
CORNER_RADIUS = 16


class GlassWindow(QWidget):
    """所有窗口的基类。子类只需要往 `self.body` 里摆控件。"""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Window)
        # 只为「圆角 + 阴影留白」这一件事：底色在 paintEvent 里画成不透明（ADR-016）
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setMinimumSize(900, 600)
        self.setMouseTracking(True)

        self._margin = SHADOW
        self._cursor_edge = 0

        self.body = QWidget(self)
        self.body.setObjectName("root")
        self.body.setMouseTracking(True)
        self._outer = QVBoxLayout(self)
        self._outer.setContentsMargins(SHADOW, SHADOW, SHADOW, SHADOW)
        self._outer.setSpacing(0)
        self._outer.addWidget(self.body)

    # ------------------------------------------------------------ 外观
    def changeEvent(self, event: QEvent) -> None:  # noqa: N802
        if event.type() == QEvent.Type.WindowStateChange:
            self._sync_maximized_chrome()
            # 标题栏在子类里；窗口状态变了，最大化按钮的符号与提示也要跟着换
            bar = getattr(self, "title_bar", None)
            if bar is not None:
                bar.sync_state()
        super().changeEvent(event)

    def _sync_maximized_chrome(self) -> None:
        """最大化时去掉阴影留白并改为直角：留白会让窗口比屏幕小一圈，看着像没最大化。"""
        margin = 0 if self.isMaximized() else SHADOW
        if margin != self._margin:
            self._margin = margin
            self._outer.setContentsMargins(margin, margin, margin, margin)
            self.update()

    def paintEvent(self, _event) -> None:  # noqa: N802
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        rect = self.rect()
        if self.isMaximized():
            p.fillRect(rect, QColor(*theme.WINDOW_SOLID))
            return

        inner = rect.adjusted(self._margin, self._margin, -self._margin, -self._margin)

        # 柔和阴影：由外向内叠若干层极低 alpha 的圆角，越靠近窗口越深。
        # QGraphicsDropShadowEffect 对顶层窗口无效，只能这样堆。
        for i in range(SHADOW, 0, -1):
            a = int(16 * (1 - i / SHADOW) ** 2.4)
            if a <= 0:
                continue
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(0, 0, 0, a))
            r = inner.adjusted(-i, -i, i, i)
            p.drawRoundedRect(r, CORNER_RADIUS + i, CORNER_RADIUS + i)

        path = QPainterPath()
        path.addRoundedRect(inner, CORNER_RADIUS, CORNER_RADIUS)

        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(*theme.WINDOW_BG))
        p.drawPath(path)

        # 顶部高光：一条从 22 淡到 0 的白，把平面色块分出「受光面」，是观感的主要来源
        p.save()
        p.setClipPath(path)
        grad = QLinearGradient(QPointF(inner.topLeft()), QPointF(inner.left(), inner.top() + 120))
        grad.setColorAt(0.0, QColor(255, 255, 255, 22))
        grad.setColorAt(1.0, QColor(255, 255, 255, 0))
        p.setBrush(grad)
        p.setPen(Qt.PenStyle.NoPen)
        p.drawRect(inner)
        p.restore()

        # 描边：1 px 半透明白，把「一块深色」变成「一块有边缘厚度的面板」
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.setPen(QPen(QColor(255, 255, 255, 46), 1))
        p.drawPath(path)

    # ------------------------------------------------------------ 缩放
    def _edges_at(self, pos) -> Qt.Edge:
        if self.isMaximized():
            return Qt.Edge(0)
        r = self.rect().adjusted(self._margin, self._margin, -self._margin, -self._margin)
        edge = Qt.Edge(0)  # 必须从 Flag 起步：`int |= Qt.Edge` 会抛 TypeError
        if pos.y() <= r.top() + EDGE:
            edge |= Qt.Edge.TopEdge
        if pos.y() >= r.bottom() - EDGE:
            edge |= Qt.Edge.BottomEdge
        if pos.x() <= r.left() + EDGE:
            edge |= Qt.Edge.LeftEdge
        if pos.x() >= r.right() - EDGE:
            edge |= Qt.Edge.RightEdge
        return Qt.Edge(edge)

    @staticmethod
    def _cursor_for(edge: Qt.Edge) -> Qt.CursorShape:
        if edge in (Qt.Edge.LeftEdge | Qt.Edge.TopEdge, Qt.Edge.RightEdge | Qt.Edge.BottomEdge):
            return Qt.CursorShape.SizeFDiagCursor
        if edge in (Qt.Edge.RightEdge | Qt.Edge.TopEdge, Qt.Edge.LeftEdge | Qt.Edge.BottomEdge):
            return Qt.CursorShape.SizeBDiagCursor
        if edge & (Qt.Edge.LeftEdge | Qt.Edge.RightEdge):
            return Qt.CursorShape.SizeHorCursor
        if edge & (Qt.Edge.TopEdge | Qt.Edge.BottomEdge):
            return Qt.CursorShape.SizeVerCursor
        return Qt.CursorShape.ArrowCursor

    def mouseMoveEvent(self, event) -> None:  # noqa: N802
        edge = self._edges_at(event.position().toPoint())
        if edge != self._cursor_edge:
            self._cursor_edge = edge
            self.setCursor(self._cursor_for(edge))
        super().mouseMoveEvent(event)

    def mousePressEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            edge = self._edges_at(event.position().toPoint())
            if edge:
                handle = self.windowHandle()
                if handle is not None:
                    handle.startSystemResize(edge)
                event.accept()
                return
        super().mousePressEvent(event)

    def mouseDoubleClickEvent(self, event) -> None:  # noqa: N802
        # 双击边缘不该最大化（那里是缩放热区）
        if not self._edges_at(event.position().toPoint()):
            self.toggle_maximized()
        event.accept()

    def toggle_maximized(self) -> None:
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()
