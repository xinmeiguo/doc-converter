"""docconv — 本地批量文档格式转换。

这里放一段**必须在任何子模块之前**执行的引导代码。它解决的是打包后的真实故障：

绿色目录版用 **embeddable Python**，只要存在 `python313._pth`，解释器就进入 isolated 模式，
`.pth` 文件一律不执行。pywin32 的 DLL（`pywintypes313.dll` / `pythoncom313.dll`）落在
`lib/pywin32_system32/`，而 Python 3.8 起**不再从 `sys.path` 搜索扩展模块的 DLL 依赖**。

实测（2026-12-10，`python -S` 模拟 isolated 模式）：

- `import pywintypes` / `import pythoncom` **能成功**——这两个是 py 桩模块，
  `pywintypes.py` 内部会 `import pywin32_system32`（隐式命名空间包）再用
  `ExtensionFileLoader` 显式加载 DLL，绕过了 Windows 的搜索规则。
- `import win32api` **会失败**：`ImportError: DLL load failed while importing win32api:
  找不到指定的模块。` 它是静态链接 DLL 的 pyd，只能走 Windows 搜索路径。
  而 `util/procs.py` 依赖 `win32api`（枚举/终止残留 Word 进程），断了就等于
  残留 COM 进程清理全失效。

所以必须显式 `os.add_dll_directory()`。放在包的 `__init__` 里，任何入口（CLI / GUI / 测试）
第一行 import 就生效，不依赖安装形态。顺带纠正一个常见误解：`pywin32.pth` 里那行
`import pywin32_bootstrap` 在 pywin32 312 里其实是**死引用**（该文件并不存在），
venv 里能用靠的是上面 py 桩模块的兜底 + postinstall 落盘位置，不是 bootstrap。
"""

from __future__ import annotations

import contextlib
import os
import sys
import tempfile
from pathlib import Path

__version__ = "1.0.0"  # 与安装器注册表 / .rc 的 FILEVERSION 保持一致

# 加过的目录：add_dll_directory 返回句柄，重复调用会一直累积，故只做一次。
_DLL_DIRS_ADDED = False


def _ensure_writable_temp() -> None:
    """保证 TEMP/TMP 指向真正可写的目录。

    `import win32com.client` 会初始化 gen_py 缓存，位置由 TEMP 推导；TEMP 缺失或只读时
    它会退化到 `%WINDIR%\\gen_py`，普通用户无权写入，于是 import 阶段直接抛异常，
    整个程序起不来（实测：`FileNotFoundError: C:\\WINDOWS\\gen_py\\3.13\\dicts.dat`）。
    pdf2docx 渲染中间图片也落在 TEMP，同样受影响。

    真实机器上 TEMP 必然存在，这段只在受限环境里生效；正常情况下开销是一次
    mkstemp+unlink（约 1 ms），不拖启动。
    """
    for key in ("TEMP", "TMP"):
        val = os.environ.get(key)
        if not val or not Path(val).is_dir():
            continue
        try:
            fd, name = tempfile.mkstemp(dir=val, prefix="docconv-probe-")
            os.close(fd)
        except OSError:
            continue
        with contextlib.suppress(OSError):
            os.unlink(name)  # 删不掉也说明目录可写（某些沙箱只拦删除）
        os.environ["TEMP"] = os.environ["TMP"] = val
        return

    fallback = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "docconv" / "tmp"
    try:
        fallback.mkdir(parents=True, exist_ok=True)
        os.environ["TEMP"] = os.environ["TMP"] = str(fallback)
    except OSError:  # 连兜底都建不了：让 pywin32 按它的默认路径去试
        pass


def _bootstrap_pywin32() -> None:
    """把 pywin32 的 DLL 目录挂进进程的 DLL 搜索路径（幂等）。"""
    global _DLL_DIRS_ADDED
    if _DLL_DIRS_ADDED or sys.platform != "win32" or not hasattr(os, "add_dll_directory"):
        return
    _DLL_DIRS_ADDED = True

    roots = [Path(p) for p in sys.path if p]
    # 打包布局是 <root>/lib/pywin32_system32；venv 布局是 site-packages/pywin32_system32。
    # 两种都试，换布局不用改代码。也用 sys.prefix 兜一层（embeddable 的 runtime/ 目录）。
    candidates = roots + [Path(sys.prefix), Path(sys.prefix) / "Lib" / "site-packages"]
    seen: set[Path] = set()
    for base in candidates:
        for cand in (base / "pywin32_system32", base.parent / "pywin32_system32"):
            if cand in seen or not cand.is_dir():
                continue
            seen.add(cand)
            try:
                os.add_dll_directory(str(cand))
            except OSError:  # 目录不可访问（权限/已移除）：不因此阻断整个程序
                pass


_ensure_writable_temp()
_bootstrap_pywin32()
