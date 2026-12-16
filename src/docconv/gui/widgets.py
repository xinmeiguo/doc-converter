"""界面零件：应用标记、自绘标题栏、卡片、状态徽标。

标题栏按钮的符号（最小化/最大化/还原/关闭）用 `QPainter` 画线段，不用字体图标：
Segoe Fluent Icons 在精简版 Windows 上可能缺失，缺了就是四个方框，很廉价。
"""

from __future__ import annotations

from typing import ClassVar

from PySide6.QtCore import QPointF, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QLinearGradient, QPainter, QPen
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSizePolicy,
    QStyle,
    QStyledItemDelegate,
    QVBoxLayout,
    QWidget,
)

from . import theme


class AppMark(QWidget):
    """左上角标记：蓝色渐变圆角块 + 白色「文档」剪影。"""

    def __init__(self, size: int = 26, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._size = size
        self.setFixedSize(size, size)

    def paintEvent(self, _event) -> None:  # noqa: N802
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        r = QRectF(0, 0, self._size, self._size)
        grad = QLinearGradient(r.topLeft(), r.bottomRight())
        grad.setColorAt(0.0, QColor(0x6E, 0x9B, 0xFF))
        grad.setColorAt(1.0, QColor(0x4A, 0x57, 0xD6))
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(grad)
        p.drawRoundedRect(r, self._size * 0.29, self._size * 0.29)

        # 文档：一张白纸 + 右下角折角，比「大写字母」更能说明这是文档工具
        p.setBrush(QColor(255, 255, 255, 232))
        page = QRectF(self._size * 0.28, self._size * 0.22, self._size * 0.44, self._size * 0.56)
        p.drawRoundedRect(page, 2.2, 2.2)
        p.setBrush(QColor(0x4A, 0x57, 0xD6, 180))
        for i in range(3):
            y = page.top() + page.height() * (0.34 + i * 0.20)
            p.drawRoundedRect(QRectF(page.left() + 2.6, y, page.width() - 5.2, 1.6), 0.8, 0.8)


class WinButton(QPushButton):
    """标题栏按钮：符号自绘，悬停才显形。"""

    MINIMIZE, MAXIMIZE, RESTORE, CLOSE = "min", "max", "restore", "close"

    def __init__(self, kind: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._kind = kind
        self.setObjectName("winClose" if kind == self.CLOSE else "winBtn")
        self.setFixedSize(38, 28)
        self.setCursor(Qt.CursorShape.ArrowCursor)
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.setToolTip(
            {"min": "最小化", "max": "最大化", "restore": "还原", "close": "关闭"}[kind]
        )

    def set_kind(self, kind: str) -> None:
        if kind != self._kind:
            self._kind = kind
            self.update()

    def paintEvent(self, event) -> None:  # noqa: N802
        super().paintEvent(event)  # 让 QSS 先把悬停底色画出来
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        c = self.rect().center()
        w, h = 10.0, 10.0
        cx, cy = c.x() + 0.5, c.y() + 0.5
        p.setPen(QPen(self.palette().color(self.foregroundRole()), 1.15))
        if self._kind == self.MINIMIZE:
            p.drawLine(QPointF(cx - w / 2, cy + 0.5), QPointF(cx + w / 2, cy + 0.5))
        elif self._kind == self.MAXIMIZE:
            p.drawRect(QRectF(cx - w / 2, cy - h / 2, w, h))
        elif self._kind == self.RESTORE:
            p.drawRect(QRectF(cx - w / 2, cy - h / 2 + 1.5, w - 1.5, h - 1.5))
            p.drawLine(QPointF(cx - w / 2 + 1.5, cy - h / 2), QPointF(cx + w / 2, cy - h / 2))
            p.drawLine(QPointF(cx + w / 2, cy - h / 2), QPointF(cx + w / 2, cy + h / 2 - 1.5))
        else:  # close
            p.drawLine(QPointF(cx - w / 2, cy - h / 2), QPointF(cx + w / 2, cy + h / 2))
            p.drawLine(QPointF(cx + w / 2, cy - h / 2), QPointF(cx - w / 2, cy + h / 2))


class TitleBar(QWidget):
    """自绘标题栏：拖动、双击最大化、右侧三个窗控按钮。"""

    HEIGHT = 54

    def __init__(self, title: str, subtitle: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFixedHeight(self.HEIGHT)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.setMouseTracking(True)

        lay = QHBoxLayout(self)
        lay.setContentsMargins(20, 0, 10, 0)
        lay.setSpacing(11)

        self.mark = AppMark(26, self)
        self.title = QLabel(title, self)
        self.title.setObjectName("title")
        self.subtitle = QLabel(subtitle, self)
        self.subtitle.setObjectName("subtitle")

        lay.addWidget(self.mark)
        lay.addWidget(self.title)
        lay.addSpacing(2)
        lay.addWidget(self.subtitle)
        lay.addStretch(1)

        self.btn_min = WinButton(WinButton.MINIMIZE, self)
        self.btn_max = WinButton(WinButton.MAXIMIZE, self)
        self.btn_close = WinButton(WinButton.CLOSE, self)
        for b in (self.btn_min, self.btn_max, self.btn_close):
            lay.addWidget(b)

        self.btn_min.clicked.connect(lambda: self.window().showMinimized())
        self.btn_max.clicked.connect(lambda: self.window().toggle_maximized())
        self.btn_close.clicked.connect(lambda: self.window().close())

        self._press_at = None
        self._dragging_max = False

    def sync_state(self) -> None:
        """窗口最大化/还原后同步按钮符号与提示。"""
        maximized = self.window().isMaximized()
        self.btn_max.set_kind(WinButton.RESTORE if maximized else WinButton.MAXIMIZE)
        self.btn_max.setToolTip("还原" if maximized else "最大化")

    # ------------------------------------------------------------ 拖动
    def mousePressEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            self._press_at = event.globalPosition().toPoint()
            win = self.window()
            if not win.isMaximized():
                handle = win.windowHandle()
                if handle is not None:
                    handle.startSystemMove()
                    self._press_at = None
            else:
                self._dragging_max = True
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:  # noqa: N802
        # 最大化时系统不接受 startSystemMove，只能自己还原后接管一次。
        # 阈值 8 px：低于这个数会把「点一下标题栏」误判成拖动。
        if self._dragging_max and self._press_at is not None:
            now = event.globalPosition().toPoint()
            if (now - self._press_at).manhattanLength() > 8:
                self._dragging_max = False
                self._press_at = None
                win = self.window()
                win.showNormal()
                width = win.width()
                # 让鼠标横向落在还原后窗口的同一比例位置，视觉上「抓着标题栏继续拖」
                ratio = min(0.85, max(0.15, 0.5))
                win.move(int(now.x() - width * ratio), int(now.y() - 18))
                handle = win.windowHandle()
                if handle is not None:
                    handle.startSystemMove()
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event) -> None:  # noqa: N802
        self._dragging_max = False
        self._press_at = None
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            self.window().toggle_maximized()
            event.accept()
            return
        super().mouseDoubleClickEvent(event)


class Card(QFrame):
    """圆角半透明面板。QSS 只管底色/描边，圆角由 QSS border-radius 提供。"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("card")
        self._box = QVBoxLayout(self)
        self._box.setContentsMargins(18, 15, 18, 15)
        self._box.setSpacing(10)

    def box(self) -> QVBoxLayout:
        """卡片内容布局。**每个 Card 只有一个**，多次调用拿到的是同一个对象。"""
        return self._box


class SectionHeader(QWidget):
    """卡片内的小标题行：左标题 + 右可选说明。"""

    def __init__(self, text: str, hint: str = "", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)
        self.label = QLabel(text, self)
        self.label.setObjectName("sectionTitle")
        lay.addWidget(self.label)
        lay.addStretch(1)
        self.hint = QLabel(hint, self)
        self.hint.setObjectName("hint")
        lay.addWidget(self.hint)


class StatusDelegate(QStyledItemDelegate):
    """状态列：彩色圆点 + 文字。原生文字在深色表格里区分度太低。"""

    COLORS: ClassVar[dict[str, tuple[str, str]]] = {
        "ok": (theme.OK, "成功"),
        "failed": (theme.FAIL, "失败"),
        "skipped": (theme.SKIP, "跳过"),
        "pending": (theme.INK_FAINT, "等待"),
        "cancelled": (theme.INK_DIM, "已取消"),
    }

    def paint(self, painter: QPainter, option, index) -> None:
        status = index.data(Qt.ItemDataRole.UserRole) or ""
        color, text = self.COLORS.get(str(status), (theme.INK_DIM, str(status)))
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        bg = QColor(0, 0, 0, 0)
        if option.state & QStyle.StateFlag.State_Selected:
            bg = QColor(91, 140, 255, 48)
        painter.fillRect(option.rect, bg)

        r = option.rect
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(color))
        painter.drawEllipse(QPointF(r.left() + 13, r.center().y() + 0.5), 3.2, 3.2)

        painter.setPen(QColor(color))
        f = QFont(option.font)
        f.setPointSizeF(9.2)
        painter.setFont(f)
        painter.drawText(
            r.adjusted(23, 0, -4, 0),
            Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
            text,
        )
        painter.restore()

    def sizeHint(self, option, index) -> QSize:  # noqa: N802
        s = super().sizeHint(option, index)
        return QSize(max(s.width(), 64), max(s.height(), 30))
