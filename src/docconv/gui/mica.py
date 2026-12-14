"""窗口材质：Win11 Mica → 失败回退 Acrylic（ADR-014 第 2 条）。

> **本模块不在默认路径**（ADR-016，2026-12-10：glass 效果不做）。保留它是因为它是唯一能在
> 窗口背后做到**真模糊**的路线，留给将来确认「DWM 真的会绘制材质」的机器再评估。
> 调用前必须清楚：它只对**不透明、非分层**的窗口生效，而 `WA_TranslucentBackground`
> 必然产生 `WS_EX_LAYERED`，两者互斥——所以正常 GUI 形态下调它不会有任何视觉效果。
> 本机实测结论见 `notes/m5-acceptance-2026-12-10.md` §五。

**为什么用系统材质而不是 QSS 画假玻璃**：真材质由 DWM 合成在窗口**底下**的桌面/壁纸上，
换壁纸、滚屏、切虚拟桌面都跟着变；QSS 画的「假玻璃」是一张死图，一眼就能看出来。
代价是窗口必须无边框 + 自己在 QSS 里保持半透明底色，任何一层不透明背景都会把材质盖死。

**调用顺序有讲究**：必须先让窗口真正建出来（拿到有效的 HWND），再设材质。
`winId()` 在 show() 之前也能拿到句柄，但此时 DWM 还没给窗口建合成层，
设置会返回成功却不生效——实测踩过，所以对外只提供 `apply(window)`，内部自己等。

**失败不抛异常**：材质只是观感。设置失败就退到下一个方案，最终退到一块纯色底，
功能一行都不受影响（purpose.md：观感不得影响可用性）。
"""

from __future__ import annotations

import ctypes
import logging
import sys
from ctypes import wintypes

log = logging.getLogger(__name__)

# ---------------------------------------------------------------- Win32 常量
DWMWA_USE_IMMERSIVE_DARK_MODE = 20
DWMWA_WINDOW_CORNER_PREFERENCE = 33
DWMWA_SYSTEMBACKDROP_TYPE = 38

DWMWCP_DEFAULT = 0
DWMWCP_DONOTROUND = 1
DWMWCP_ROUND = 2
DWMWCP_ROUNDSMALL = 3

DWMSBT_AUTO = 0
DWMSBT_NONE = 1
DWMSBT_MAINWINDOW = 2  # Mica
DWMSBT_TRANSIENTWINDOW = 3  # Acrylic（Win11 原生）
DWMSBT_TABBEDWINDOW = 4  # Mica Alt

# Win10 的 SetWindowCompositionAttribute 路线
ACCENT_ENABLE_BLURBEHIND = 3
ACCENT_ENABLE_ACRYLICBLURBEHIND = 4
WCA_ACCENT_POLICY = 19

WIN11_BUILD = 22000


class _AccentPolicy(ctypes.Structure):
    _fields_ = [
        ("AccentState", ctypes.c_int),
        ("AccentFlags", ctypes.c_int),
        ("GradientColor", ctypes.c_uint32),  # AABBGGRR，注意不是 RGBA
        ("AnimationId", ctypes.c_int),
    ]


class _WinCompAttrData(ctypes.Structure):
    _fields_ = [
        ("Attribute", ctypes.c_int),
        ("Data", ctypes.POINTER(_AccentPolicy)),
        ("SizeOfData", ctypes.c_size_t),
    ]


def _dwm():
    dwmapi = ctypes.WinDLL("dwmapi")
    dwmapi.DwmSetWindowAttribute.argtypes = [
        wintypes.HWND,
        wintypes.DWORD,
        ctypes.c_void_p,
        wintypes.DWORD,
    ]
    dwmapi.DwmSetWindowAttribute.restype = ctypes.c_long
    return dwmapi


def _set_attr(dwmapi, hwnd: int, attr: int, value: int) -> bool:
    v = ctypes.c_int(value)
    hr = dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(v), ctypes.sizeof(v))
    if hr != 0:
        log.debug("DwmSetWindowAttribute(%d, %d) 失败：hr=0x%08X", attr, value, hr & 0xFFFFFFFF)
    return hr == 0


def build_number() -> int:
    return int(getattr(sys.getwindowsversion(), "build", 0))


def set_dark_titlebar(hwnd: int, dark: bool) -> None:
    """让系统画的边框/阴影跟着深浅色走。Mica 自己不看这个，但边框会。"""
    if build_number() < WIN11_BUILD:
        return
    _set_attr(_dwm(), hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, int(dark))


def _acrylic(hwnd: int, tint: int) -> bool:
    """Win10 回退：SetWindowCompositionAttribute + ACCENT_ENABLE_ACRYLICBLURBEHIND。

    `tint` 是 AABBGGRR。alpha 太高会变成一块磨砂板，太低又看不见模糊，实测 0xB4 附近最像。
    """
    try:
        user32 = ctypes.WinDLL("user32")
        fn = user32.SetWindowCompositionAttribute
    except (AttributeError, OSError):
        return False
    fn.argtypes = [wintypes.HWND, ctypes.POINTER(_WinCompAttrData)]
    fn.restype = wintypes.BOOL

    policy = _AccentPolicy(ACCENT_ENABLE_ACRYLICBLURBEHIND, 2, tint, 0)
    data = _WinCompAttrData(WCA_ACCENT_POLICY, ctypes.pointer(policy), ctypes.sizeof(policy))
    return bool(fn(hwnd, ctypes.byref(data)))


def apply(
    window,
    *,
    dark: bool = True,
    tint: int = 0xB41C1C1C,
    prefer: str = "auto",
) -> str:
    """给窗口上材质，返回实际生效的方式：`"mica"` / `"acrylic"` / `"solid"`。

    `prefer`：
      - `"auto"`：Win11 先 Mica，失败退 Acrylic；Win10 走 SetWindowCompositionAttribute。
      - `"mica"`：只要 Mica，失败仍会退 Acrylic。
      - `"acrylic"`：Win11 用 `DWMSBT_TRANSIENTWINDOW`（系统原生 Acrylic，真模糊透出桌面）。

    调用前窗口应已 `show()`（或至少已建原生窗口），否则 DWM 没有合成层可挂。
    """
    try:
        hwnd = int(window.winId())
    except Exception:  # noqa: BLE001
        return "solid"
    if not hwnd:
        return "solid"

    set_dark_titlebar(hwnd, dark)
    if prefer == "wca":
        # 强制走 Win10 的 SetWindowCompositionAttribute 路线。这是唯一会**模糊窗口背后的
        # 其他窗口**的材质——DWM 的两种 backdrop 都只采样壁纸，而 Mica 根本是不透明的。
        return "acrylic" if _acrylic(hwnd, tint) else "solid"

    if build_number() >= WIN11_BUILD:
        dwmapi = _dwm()
        # 圆角交给系统裁：自己用 QSS 圆角只能裁 Qt 画的像素，裁不到 DWM 的材质，
        # 结果就是「内容圆角、玻璃直角」。33 = DWMWA_WINDOW_CORNER_PREFERENCE。
        _set_attr(dwmapi, hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, DWMWCP_ROUND)
        order = (
            (DWMSBT_TRANSIENTWINDOW, "acrylic")
            if prefer == "acrylic"
            else (DWMSBT_MAINWINDOW, "mica")
        )
        if _set_attr(dwmapi, hwnd, DWMWA_SYSTEMBACKDROP_TYPE, order[0]):
            return order[1]
        # 首选失败时再试另一种：Mica 在部分虚拟化/远程桌面会话里会被策略禁用
        alt = (DWMSBT_TRANSIENTWINDOW, "acrylic") if order[1] == "mica" else (DWMSBT_MAINWINDOW, "mica")
        if _set_attr(dwmapi, hwnd, DWMWA_SYSTEMBACKDROP_TYPE, alt[0]):
            return alt[1]

    if _acrylic(hwnd, tint):
        return "acrylic"
    return "solid"
