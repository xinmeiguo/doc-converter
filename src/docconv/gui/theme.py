"""视觉基调：实心深色、无边框圆角、柔和高光（ADR-016）。

**glass 效果已取消**（2026-12-10，按用户决定）。原因不是"做不好看"，而是三条都堵死：

1. 本机（Win11 build 26300）DWM 对 `DWMWA_SYSTEMBACKDROP_TYPE`（Mica / Acrylic backdrop）
   与 `SetWindowCompositionAttribute`（Win10 Acrylic）**全部返回成功、读回值也正确，
   但不绘制任何材质**——系统记事本同样无材质，属环境限制。
2. 即便换了机器也不行：系统材质只对**不透明的非分层窗口**出图，而 Qt 要自绘圆角
   + 阴影就必须开 `WA_TranslucentBackground`，它必然产生 `WS_EX_LAYERED`（分层窗口被
   DWM 跳过合成）。两者原理互斥。
3. 只剩「Qt 自己半透明」这一条路，但它只是**无模糊的淡染色**：窗口压在白色文档上时
   整体发亮、表格文字发灰发花。用可读性换一层几乎看不出的色调，不划算。

因此底色全部**不透明**：观感靠圆角、1px 描边、顶部高光渐变和柔和阴影撑，不靠透明度。
系统材质的实现移到了 `tools/mica_probe.py`（只给探针用），交付包里不再携带。

配色只在这里定义一次，控件通过 objectName / 动态属性取用，避免各处散落色值。
"""

from __future__ import annotations

# ---------------------------------------------------------------- 色板
INK = "#EEF0F4"  # 主文字
INK_DIM = "#9CA3AF"  # 次要文字
INK_FAINT = "#6B7280"  # 更弱的说明
ACCENT = "#5B8CFF"  # 强调（主按钮、进度）
ACCENT_DIM = "#3F6BD6"
OK = "#4ADE80"
FAIL = "#FF7A7A"
SKIP = "#E8B85C"

# 全部不透明（alpha=255）：不做 glass，只要一块干净的深色底。
# 曾有过的半透明参数（246/252/245）实测下来唯一的收益是 3.5% 的壁纸染色，
# 代价是压在白色文档上时整体发亮、长表格文字对比度下降——收益不抵代价。
WINDOW_BG = (22, 24, 30, 255)
# 最大化时铺满整屏，用略深一点点的同一色系，避免"贴到屏幕边还在发光"的感觉
WINDOW_SOLID = (20, 22, 27, 255)
# 卡片比窗口底略暗：靠亮度差而不是透明度分层，这样在任何背景上表现一致
CARD_BG = (19, 22, 28, 255)

FONT_FAMILY = '"Microsoft YaHei UI", "Segoe UI", "PingFang SC", sans-serif'
MONO_FAMILY = '"Cascadia Mono", "Consolas", monospace'

QSS = f"""
* {{
    font-family: {FONT_FAMILY};
    font-size: 13px;
    color: {INK};
    outline: none;
}}

/* 顶层窗口自己不设背景：paintEvent 画圆角玻璃底，QSS 再画一层会把圆角盖掉 */
QWidget#root {{ background: transparent; }}

QLabel {{ background: transparent; }}
QLabel#title {{ font-size: 15px; font-weight: 600; }}
QLabel#subtitle {{ color: {INK_DIM}; font-size: 12px; }}
QLabel#sectionTitle {{ font-size: 13px; font-weight: 600; }}
QLabel#hint {{ color: {INK_DIM}; font-size: 12px; }}
QLabel#stat {{ color: {INK_DIM}; font-size: 12px; }}
QLabel#statStrong {{ font-size: 13px; font-weight: 600; }}

/* 卡片：不透明深色底 + 细描边，靠比窗口底更暗来分层（不用透明度，免得受背景影响） */
QFrame#card {{
    background: rgb({CARD_BG[0]}, {CARD_BG[1]}, {CARD_BG[2]});
    border: 1px solid rgba(255, 255, 255, 0.085);
    border-radius: 14px;
}}

QPushButton {{
    background: rgba(255, 255, 255, 0.07);
    border: 1px solid rgba(255, 255, 255, 0.10);
    border-radius: 9px;
    padding: 7px 14px;
}}
QPushButton:hover {{ background: rgba(255, 255, 255, 0.12); }}
QPushButton:pressed {{ background: rgba(255, 255, 255, 0.05); }}
QPushButton:disabled {{ color: {INK_FAINT}; background: rgba(255, 255, 255, 0.03); }}

QPushButton#primary {{
    background: {ACCENT};
    border: 1px solid {ACCENT};
    color: #0B1220;
    font-weight: 600;
    padding: 8px 22px;
}}
QPushButton#primary:hover {{ background: #6E9BFF; }}
QPushButton#primary:disabled {{
    background: rgba(91, 140, 255, 0.28);
    border-color: transparent;
    color: rgba(11, 18, 32, 0.5);
}}

QPushButton#danger {{
    background: rgba(255, 122, 122, 0.16);
    border: 1px solid rgba(255, 122, 122, 0.34);
    color: {FAIL};
}}

/* 标题栏按钮：无底、悬停才显形；关闭按钮悬停变红 */
QPushButton#winBtn {{
    background: transparent;
    border: none;
    border-radius: 6px;
    padding: 0;
    color: {INK_DIM};
    font-size: 14px;
}}
QPushButton#winBtn:hover {{ background: rgba(255, 255, 255, 0.10); color: {INK}; }}
QPushButton#winClose:hover {{ background: #E04B4B; color: #ffffff; }}

QLineEdit {{
    background: rgba(0, 0, 0, 0.22);
    border: 1px solid rgba(255, 255, 255, 0.10);
    border-radius: 9px;
    padding: 7px 10px;
    selection-background-color: {ACCENT};
}}
QLineEdit:focus {{ border: 1px solid rgba(91, 140, 255, 0.62); }}
QLineEdit[readOnly="true"] {{ color: {INK_DIM}; }}
QLineEdit:disabled {{
    color: {INK_FAINT};
    background: rgba(0, 0, 0, 0.12);
    border-color: rgba(255, 255, 255, 0.06);
}}

QComboBox {{
    background: rgba(0, 0, 0, 0.22);
    border: 1px solid rgba(255, 255, 255, 0.10);
    border-radius: 9px;
    padding: 6px 10px;
    min-width: 78px;
}}
QComboBox:hover {{ border-color: rgba(255, 255, 255, 0.20); }}
QComboBox::drop-down {{ border: none; width: 18px; }}
QComboBox QAbstractItemView {{
    background: #1B1E25;
    border: 1px solid rgba(255, 255, 255, 0.12);
    border-radius: 8px;
    selection-background-color: rgba(91, 140, 255, 0.35);
    padding: 4px;
}}

QCheckBox, QRadioButton {{ background: transparent; spacing: 7px; color: {INK}; }}
QCheckBox::indicator, QRadioButton::indicator {{
    width: 15px; height: 15px;
    border: 1px solid rgba(255, 255, 255, 0.30);
    background: rgba(0, 0, 0, 0.25);
}}
QCheckBox::indicator {{ border-radius: 4px; }}
QRadioButton::indicator {{ border-radius: 8px; }}
QCheckBox::indicator:checked, QRadioButton::indicator:checked {{
    background: {ACCENT};
    border-color: {ACCENT};
}}
QCheckBox::indicator:hover, QRadioButton::indicator:hover {{ border-color: rgba(255,255,255,0.55); }}

QProgressBar {{
    background: rgba(255, 255, 255, 0.08);
    border: none;
    border-radius: 3px;
    height: 6px;
    text-align: center;
}}
QProgressBar::chunk {{
    background: {ACCENT};
    border-radius: 3px;
}}

QTableView {{
    /* 不能写 transparent：Fusion 样式下会露出 palette 的 Base（白色），
       深色界面上就是一条刺眼的白底。给一层极淡的深色，比透明稳。 */
    background: rgba(0, 0, 0, 0.16);
    border: none;
    gridline-color: transparent;
    selection-background-color: rgba(91, 140, 255, 0.20);
    alternate-background-color: rgba(255, 255, 255, 0.022);
}}
QTableView::item {{ padding: 4px 6px; border: none; }}
QTableView::item:selected {{ color: {INK}; }}

QHeaderView {{ background: transparent; }}
QHeaderView::section {{
    background: rgba(255, 255, 255, 0.045);
    color: {INK_DIM};
    border: none;
    border-bottom: 1px solid rgba(255, 255, 255, 0.13);
    padding: 6px;
    font-size: 12px;
    font-weight: 600;
}}
QHeaderView::section:first {{ border-top-left-radius: 8px; }}
QHeaderView::section:last {{ border-top-right-radius: 8px; }}
QTableCornerButton::section {{ background: transparent; border: none; }}

QScrollBar:vertical {{ background: transparent; width: 9px; margin: 2px; }}
QScrollBar::handle:vertical {{
    background: rgba(255, 255, 255, 0.16);
    border-radius: 4px;
    min-height: 28px;
}}
QScrollBar::handle:vertical:hover {{ background: rgba(255, 255, 255, 0.28); }}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
QScrollBar:horizontal {{ background: transparent; height: 9px; }}
QScrollBar::handle:horizontal {{ background: rgba(255,255,255,0.16); border-radius: 4px; min-width: 28px; }}

QToolTip {{
    background: #1F232B;
    color: {INK};
    border: 1px solid rgba(255, 255, 255, 0.14);
    border-radius: 6px;
    padding: 5px 8px;
}}
"""
