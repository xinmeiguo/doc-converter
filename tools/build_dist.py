"""构建绿色目录版（ADR-013）。

产物布局：

    dist/docconv/
    ├── runtime/          python-3.13.x-embed-amd64（官方 embeddable）
    │   └── python313._pth   ← 由本脚本改写
    ├── lib/              pip install --target 的依赖
    ├── src/docconv/      源码
    ├── config.toml       配置样例
    ├── docconv.bat       双击入口
    └── README.md

用法：

    python tools/build_dist.py                          # 完整构建（含裁剪）
    python tools/build_dist.py --no-prune               # 不裁剪，用于定位「裁剪删多了」
    python tools/build_dist.py --skip-pip               # 保留 lib/，只更新 runtime/源码/入口
    python tools/build_dist.py --native-python <dir>    # 用官方安装版 exe 替换 embeddable exe
    python tools/build_dist.py --launcher               # 编译轻量启动器 docconv.exe（无黑框）

**为什么不用 PyInstaller**：见 ADR-013。启动自解压 100+ MB 与 Defender 误报都是实打实的成本。
**为什么 --target 而不是复制 venv**：目标机不许依赖本机 venv 的路径与 pyvenv.cfg；
`--target` 装出来的目录是自包含的，且能顺带验证「全新环境一次装成功」（T6.1）。

**关于删除**：本机沙箱会拦截部分删除操作（见工作区记忆）。所以重建 dist 时先尝试
`shutil.rmtree`，失败则把旧目录改名成 `docconv.old-<时间戳>` 后继续——绝不静默复用旧内容
（旧 lib 残留会让「明明改了依赖却还是旧版本」这种问题查很久）。

**`--launcher`**：编译 `tools/docconv_launcher.rs` 成 4.8 MB 的 `docconv.exe`
（Windows GUI 子系统、静态 CRT）。双击无黑框、带参数走 CLI，仍与目录里的 runtime/lib/src 配套。
不依赖 cargo/外部 crate，只用两个 Win32 API，避开本机沙箱删除拦截和 msvc 工具链缺失。
需要构建机装 Rust GNU 工具链；没有时跳过，用户仍可用 `docconv.bat`。

**`--native-python` 的来历**（2026-12-10 实测，详见 ADR-018 / notes/m6）：
官方 embeddable 的 exe 在本机构造 `QApplication` 要 ~8.7 s，而官方安装版的 exe 只要 ~4.4 s
（同目录、同 `_pth`、同 DLL、同 PySide6，只换 exe，差 4.3 s）。差异在 exe 的 manifest/PE 头，
不在依赖。CLI 冷启动两者都是 ~0.18 s，所以**这个优化只影响 GUI 启动**。
默认不启用：目标机不一定有官方安装版 Python，写死本机路径会破坏可复现性。
构建者若本机装了同版本官方 Python，可用 `--native-python <dir>` 将其 exe/DLL 换入产物。
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import time
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

PY_VER = "3.13.14"  # 与开发 venv 完全一致：编译扩展（cv2/pymupdf/PySide6）都是 cp313
EMBED_URL = f"https://www.python.org/ftp/python/{PY_VER}/python-{PY_VER}-embed-amd64.zip"
CACHE = ROOT / ".cache"
DIST_ROOT = ROOT / "dist"


# ---------------------------------------------------------------- 工具
def step(msg: str) -> None:
    print(f"\n\033[36m==> {msg}\033[0m")


def warn(msg: str) -> None:
    print(f"\033[33m[警告] {msg}\033[0m")


def _rmtree(path: Path) -> None:
    """删除目录；删不掉就改名挪开，避免旧内容混进新产物。"""
    if not path.exists():
        return
    try:
        shutil.rmtree(path)
        return
    except Exception as exc:  # noqa: BLE001
        warn(f"无法删除 {path.name}（{exc}），改为改名挪开")
    backup = path.with_name(f"{path.name}.old-{time.strftime('%m%d-%H%M%S')}")
    try:
        path.rename(backup)
        print(f"    旧目录已挪到 {backup.name}")
    except Exception as exc:
        raise SystemExit(f"旧目录既删不掉也挪不开，请手动清理：{path}\n{exc}") from exc


def _dir_size(path: Path) -> int:
    total = 0
    for p in path.rglob("*"):
        try:
            if p.is_file():
                total += p.stat().st_size
        except OSError:
            pass
    return total


def _fmt(n: int) -> str:
    return f"{n / 1024 / 1024:.1f} MB"


# ---------------------------------------------------------------- 1. runtime
def fetch_runtime(cache: Path = CACHE) -> Path:
    """下载 embeddable zip（有缓存则复用）。返回 zip 路径。"""
    cache.mkdir(parents=True, exist_ok=True)
    name = EMBED_URL.rsplit("/", 1)[-1]
    target = cache / name
    if target.is_file() and target.stat().st_size > 8_000_000:
        print(f"    复用缓存 {target.name}（{_fmt(target.stat().st_size)}）")
        return target
    print(f"    下载 {EMBED_URL}")
    tmp = target.with_suffix(".part")
    with urllib.request.urlopen(EMBED_URL, timeout=120) as resp, tmp.open("wb") as fh:
        shutil.copyfileobj(resp, fh)
    tmp.rename(target)
    print(f"    完成 {_fmt(target.stat().st_size)}")
    return target


def write_pth(runtime: Path) -> Path:
    """改写 python3XX._pth。

    这个文件一旦存在，解释器即进入 isolated 模式：sys.path 完全由它决定，
    `.pth` 文件不处理，PYTHONPATH 也被忽略。所以**必须**把所有要 import 的目录写全，
    漏一个就是打包后 `ModuleNotFoundError`。

    pywin32 的三个子目录是硬性要求：`win32/`（含 `_win32sysloader`）、
    `win32/lib/`（`pywintypes.py`、`win32con.py`）。DLL 目录则靠
    `docconv/__init__.py` 里的 `add_dll_directory`（sys.path 对 DLL 无效）。
    """
    pth = next(runtime.glob("python*._pth"), None)
    if pth is None:
        # 某些版本没有附带 _pth，就自己建一个（名字必须与 pythonXY.dll 对应）
        major_minor = "".join(str(v) for v in sys.version_info[:2])
        pth = runtime / f"python{major_minor}._pth"

    lines = [
        f"{pth.stem.split('_')[0]}.zip",  # 标准库 zip，必须在第一行
        ".",
        r"..\lib",
        r"..\lib\win32",
        r"..\lib\win32\lib",
        r"..\src",
        "",
        "# import site 保持注释：embeddable 不需要 site-packages 机制，",
        "# 且开启后会把用户级 site-packages 也拉进来，破坏「解压即用、不受本机 Python 影响」。",
    ]
    pth.write_text("\n".join(lines), encoding="utf-8")
    print(f"    写入 {pth.relative_to(runtime.parent)}")
    for line in lines[:6]:
        print(f"      {line}")
    return pth


# ---------------------------------------------------------------- 1b. 可选：替换运行时 exe
NATIVE_FILES = ("python.exe", "pythonw.exe", "python313.dll", "python3.dll")


def replace_runtime_exe(runtime: Path, native_dir: Path) -> None:
    """用官方安装版 Python 的 exe/DLL 覆盖 embeddable 的同名文件（ADR-018）。

    只换这 4 个文件，不动 `_pth`、标准库 zip 和 lib/。替换前后用同一个解释器验证过
    `doctor`、两侧转换与 GUI，行为一致，差别只在 GUI 的 QApplication 构造耗时。

    版本必须一致：exe 找同目录的 `python313.dll`，混用 3.12/3.13 会直接起不来。
    """
    native = Path(native_dir).resolve()
    missing = [f for f in NATIVE_FILES if not (native / f).is_file()]
    if missing:
        raise SystemExit(f"--native-python 目录缺少文件：{', '.join(missing)}\n  目录：{native}")

    # 用 native 自己的 exe 读版本，确认与产物 ABI 相同（都是 cp313）
    probe = subprocess.run(
        [str(native / "python.exe"), "-c", "import sys;print('%d.%d' % sys.version_info[:2])"],
        capture_output=True, text=True,
    )
    ver = probe.stdout.strip()
    if ver != "3.13":
        raise SystemExit(f"--native-python 版本是 {ver or '未知'}，产物要求 3.13（ABI 必须一致）")

    for name in NATIVE_FILES:
        src = native / name
        dst = runtime / name
        shutil.copy2(src, dst)
        print(f"    {name}: {dst.stat().st_size:,} B  ← 官方安装版")
    print("    已用官方安装版 exe/DLL 覆盖（QApplication 构造约省 4 s；CLI 无差别）")


# ---------------------------------------------------------------- 1c. 可选：编译轻量启动器
def build_launcher(dist: Path) -> None:
    """用 rustc 直接编译 docconv.exe（ADR-019）。失败只警告，不阻断构建。

    不用 cargo：本机沙箱删除拦截会让 cargo 在清理临时目录时挂起；本启动器
    只依赖 kernel32/user32 两个系统 DLL，不需要任何 crate。

    图标/版本信息走 windres 编译的 .res（tools/docconv_launcher.rc），
    作为额外链接输入交给 rustc；windres 缺失时退回无图标编译，不阻断。
    """
    src = ROOT / "tools" / "docconv_launcher.rs"
    if not src.is_file():
        warn(f"找不到启动器源码 {src}，跳过")
        return
    rustc = shutil.which("rustc")
    if not rustc:
        warn("本机没有 rustc，跳过 docconv.exe（docconv.bat 仍可用）")
        return

    # 先编资源（图标 + VERSIONINFO）
    link_args: list[str] = []
    rc = ROOT / "tools" / "docconv_launcher.rc"
    windres = shutil.which("windres")
    if rc.is_file() and windres:
        res = ROOT / "tools" / "docconv_launcher_res.o"
        rr = subprocess.run(
            [windres, str(rc), "-O", "coff", "-o", str(res)],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        if rr.returncode == 0:
            link_args = ["-C", f"link-arg={res}"]
        else:
            warn(f"windres 编译资源失败，图标将缺失：\n{rr.stderr[-600:]}")

    cmd = [
        rustc, "+stable-x86_64-pc-windows-gnu", "-O",
        "-C", "target-feature=+crt-static",
        *link_args,
        str(src), "-o", str(dist / "docconv.exe"),
    ]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        warn(f"rustc 编译失败（docconv.bat 仍可用）：\n{r.stderr[-1200:]}")
        return
    exe = dist / "docconv.exe"
    # 校验子系统必须是 Windows GUI（2），否则双击仍会闪黑框
    pe = exe.read_bytes()[:0x400]
    try:
        import struct

        pe_off = struct.unpack_from("<I", pe, 0x3C)[0]
        # PE\0\0(4) + COFF 头(20) = 可选头起点；Subsystem 在可选头偏移 68（PE32/PE32+ 一致）
        subsystem = struct.unpack_from("<H", pe, pe_off + 24 + 68)[0]
        if subsystem != 2:
            warn(f"docconv.exe 子系统是 {subsystem}（应为 2 = Windows GUI），可能仍闪黑框")
    except (struct.error, IndexError):
        pass
    print(f"    docconv.exe：{exe.stat().st_size:,} B（Windows GUI，无黑框）")


# ---------------------------------------------------------------- 2. 依赖
def install_libs(python: Path, lib_dir: Path, req: Path) -> None:
    """用开发 venv 的 pip 装到 lib/（--target），要求全部是 wheel。"""
    py = Path(sys.executable)
    cmd = [
        str(py), "-m", "pip", "install",
        "--target", str(lib_dir),
        "--requirement", str(req),
        "--only-binary=:all:",   # 禁止源码编译：目标机没编译链，源码包装出来也用不了
        "--no-warn-script-location",
        "--disable-pip-version-check",
        "--no-input",
    ]
    print("    " + " ".join(cmd[1:]))
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        print(r.stdout[-3000:])
        print(r.stderr[-3000:])
        raise SystemExit(f"pip --target 失败（退出码 {r.returncode}）")
    tail = [ln for ln in r.stdout.strip().splitlines() if ln.strip()][-3:]
    for ln in tail:
        print(f"    {ln}")


# ---------------------------------------------------------------- 3. 源码与入口
def copy_src(src_dir: Path) -> None:
    """复制包源码；跳过 __pycache__（它会带着开发机的绝对路径，纯负担）。"""
    shutil.copytree(
        ROOT / "src" / "docconv",
        src_dir / "docconv",
        ignore=shutil.ignore_patterns("__pycache__", "*.pyc"),
    )


# 全 ASCII：cmd 用系统 ANSI 代码页（中文系统 936）解析 .bat 文件本身，
# 一旦脚本里出现 UTF-8 中文，注释行会被切成乱码并当成命令执行
# （实测：`'潰锛涘甫鍙傛暟' 不是内部或外部命令`）。中文输出一律交给 Python 负责。
BAT = r"""@echo off
rem docconv launcher (green build, ADR-013)
rem no args = GUI; with args = CLI, e.g.  docconv.bat doctor
setlocal
cd /d "%~dp0"

rem Always use the interpreter shipped in this folder: never look at system PATH,
rem so it does not matter whether the machine has Python installed.
set "PY=%~dp0runtime\python.exe"
if not exist "%PY%" (
    echo.
    echo [ERROR] runtime\python.exe not found.
    echo         This folder is incomplete; please re-extract the package.
    echo.
    pause
    exit /b 2
)

if "%~1"=="" goto gui

rem ---- CLI mode ----
rem Switch to UTF-8: Chinese filenames and symbols like the check mark are
rem mangled by the legacy 936 code page. Remember the previous code page and
rem restore it before exit, so the user's console is left as it was.
set "OCP="
for /f "tokens=2 delims=:" %%A in ('chcp') do set "OCP=%%A"
set "OCP=%OCP: =%"
chcp 65001 >nul

"%PY%" -m docconv.cli %*
set "RC=%ERRORLEVEL%"

if defined OCP chcp %OCP% >nul
if not "%RC%"=="0" if defined DOCCONV_PAUSE pause
exit /b %RC%

:gui
rem pythonw.exe opens no console window, so double-clicking shows no black flash.
rem If startup fails, the GUI writes the traceback to
rem %LOCALAPPDATA%\docconv\startup-error.log and shows a message box.
start "" "%~dp0runtime\pythonw.exe" -m docconv.gui
exit /b 0
"""

CONFIG_TOML = """# docconv 配置（design.md §6）。删掉某一段即用内置默认值。
# 命令行参数优先级高于本文件。
# 本文件放在程序目录，启动时自动读取；写错会直接报错，不会静默退回默认值。

[output]
dir = "out"              # 相对路径按当前工作目录解析（绿色版即程序目录）
keep_structure = true    # 保持输入的子目录结构
on_conflict = "suffix"   # suffix：重名加序号；fail：重名即跳过（记 name_conflict）

[engine]
docx2pdf = "auto"        # auto | word | wps
pdf2docx = "pdf2docx"    # pdf2docx | docling
timeout_s = 120.0        # 单文件超时（秒）
workers = 1              # 并行进程数；GUI 会按文件量自动决定，不读这里

[qc]
enabled = true
text_min = 0.995         # 文本一致率门禁（Word 导出实测可达 1.0000）
table_min = 0.95
pdf2docx_big_table_min = 0.90   # 大表（行数≥5）数量比；个数比只作诊断
pdf2docx_table_shape_min = 0.85

[fonts]
report_missing = true

[log]
level = "info"
"""


def write_entries(dist: Path) -> None:
    # 用 ascii 写：万一混入非 ASCII 字符会在这里立刻抛错，而不是等到用户机器上
    # 变成「'潰锛涘甫鍙傛暟' 不是内部或外部命令」。CRLF 是 cmd 的硬要求。
    (dist / "docconv.bat").write_text(BAT, encoding="ascii", newline="\r\n")
    (dist / "config.toml").write_text(CONFIG_TOML, encoding="utf-8")
    print("    写入 docconv.bat / config.toml")


# ---------------------------------------------------------------- 4. 裁剪
# 只删「确定用不到」的东西，每一条都要能说清为什么。
PYSIDE_KEEP_PLUGINS = {
    "platforms": {"qwindows.dll"},            # 唯一的真实平台插件（offscreen 测试用 qoffscreen）
    "styles": None,                           # 整个目录保留：QSS 之下仍要原生 style 兜底
    "imageformats": {"qico.dll", "qjpeg.dll", "qsvg.dll", "qgif.dll"},  # 图标/截图
    "iconengines": None,
}

PYSIDE_DROP_DIRS = [
    "qml",            # 未使用 QtQuick
    "translations",   # 界面全中文自绘，不用 Qt 自带翻译
]


def prune(lib: Path, dist: Path) -> None:
    """裁剪体积。默认关闭，用 --prune 打开。"""
    freed = 0

    # --- PySide6：删掉非 Widgets 用到的 Qt 模块 ---
    pyside = lib / "PySide6"
    if pyside.is_dir():
        drop_dll_prefix = (
            "Qt6Qml", "Qt6Quick", "Qt6Designer", "Qt6Labs", "Qt6Network",
            "Qt6Sql", "Qt6Test", "Qt6Concurrent", "Qt6OpenGL", "Qt6Pdf",
            "Qt6Help", "Qt6Multimedia", "Qt6Positioning", "Qt6Sensors",
            "Qt6SerialPort", "Qt6Bluetooth", "Qt6Nfc", "Qt6RemoteObjects",
            "Qt6Scxml", "Qt6StateMachine", "Qt6TextToSpeech", "Qt6WebChannel",
            "Qt6WebSockets", "Qt6HttpServer", "Qt6VirtualKeyboard", "Qt6SpatialAudio",
            "Qt6Graphs", "Qt6DataVisualization", "Qt6Charts", "Qt6SvgWidgets",
            "Qt6UiTools", "Qt6UiPlugin", "Qt6AxContainer", "Qt6AxBase", "Qt6WinUIAutomation",
        )
        # opengl32sw 是软件 OpenGL 后端（Qt 自带 mesa），纯 Widgets 程序不需要
        misc = ("opengl32sw.dll", "qt6pdf.dll")

        for p in pyside.iterdir():
            drop = p.name.startswith(drop_dll_prefix) or p.name.lower() in misc
            if p.is_dir() and p.name in PYSIDE_DROP_DIRS:
                drop = True
            if drop:
                size = _dir_size(p) if p.is_dir() else p.stat().st_size
                _rmtree(p) if p.is_dir() else p.unlink(missing_ok=True)
                freed += size

        plugins = pyside / "plugins"
        if plugins.is_dir():
            for sub in plugins.iterdir():
                if not sub.is_dir():
                    continue
                keep = PYSIDE_KEEP_PLUGINS.get(sub.name, set())
                if sub.name not in PYSIDE_KEEP_PLUGINS:
                    freed += _dir_size(sub)
                    _rmtree(sub)
                    continue
                if keep is None:
                    continue
                for f in sub.iterdir():
                    if f.is_file() and f.name not in keep:
                        freed += f.stat().st_size
                        f.unlink(missing_ok=True)

    # --- cv2：视频编解码 dll（PDF 处理不涉及视频）---
    cv2 = lib / "cv2"
    if cv2.is_dir():
        for f in cv2.glob("opencv_videoio_ffmpeg*.dll"):
            freed += f.stat().st_size
            f.unlink(missing_ok=True)

    # --- 通用：pip/setuptools 不随产物分发；__pycache__ 里留着开发机绝对路径 ---
    for name in ("pip", "setuptools", "pkg_resources", "wheel"):
        p = lib / name
        if p.is_dir():
            freed += _dir_size(p)
            _rmtree(p)

    n = 0
    for p in list(lib.rglob("__pycache__")):
        freed += _dir_size(p)
        _rmtree(p)
        n += 1

    print(f"    裁剪释放约 {_fmt(freed)}（清掉 {n} 个 __pycache__）")


# ---------------------------------------------------------------- 主流程
def main() -> int:
    ap = argparse.ArgumentParser(description="构建 docconv 绿色目录版")
    ap.add_argument("--out", default=str(DIST_ROOT / "docconv"), help="产物目录")
    ap.add_argument("--no-prune", action="store_true", help="不做体积裁剪（排查用）")
    ap.add_argument("--skip-pip", action="store_true", help="复用已装好的 lib/（只改源码时用）")
    ap.add_argument("--native-python", default=None, metavar="DIR",
                    help="用该目录的官方安装版 python.exe/pythonw.exe/python313.dll/python3.dll "
                         "覆盖 embeddable 版本，缩短 GUI 启动（版本须为 3.13）")
    ap.add_argument("--launcher", action="store_true",
                    help="编译轻量启动器 docconv.exe（需 rustc；失败只警告不阻断）")
    args = ap.parse_args()

    dist = Path(args.out).resolve()
    t0 = time.perf_counter()
    print(f"构建目标：{dist}")

    step("1/5 准备 embeddable runtime")
    zip_path = fetch_runtime()
    runtime = dist / "runtime"
    lib = dist / "lib"
    if args.skip_pip and lib.is_dir():
        print("    --skip-pip：保留现有 lib/")
    else:
        _rmtree(lib)
    _rmtree(runtime)
    dist.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path) as zf:
        zf.extractall(runtime)
    print(f"    解压 {len(list(runtime.iterdir()))} 个文件 → runtime/")
    write_pth(runtime)
    if args.native_python:
        print("    可选优化：替换运行时 exe（ADR-018）")
        replace_runtime_exe(runtime, Path(args.native_python))

    step("2/5 安装依赖到 lib/")
    if args.skip_pip and lib.is_dir():
        print("    跳过（复用）")
    else:
        lib.mkdir(parents=True, exist_ok=True)
        install_libs(runtime / "python.exe", lib, ROOT / "requirements.txt")

    step("3/5 复制源码")
    src = dist / "src"
    _rmtree(src)
    copy_src(src)
    n = len(list((src / "docconv").rglob("*.py")))
    print(f"    {n} 个 .py 模块")

    step("4/5 写入入口与配置")
    write_entries(dist)
    if args.launcher:
        build_launcher(dist)
    readme = ROOT / "README.md"
    if readme.is_file():
        shutil.copy2(readme, dist / "README.md")
        print("    复制 README.md")
    else:
        warn("README.md 尚不存在，产物里缺说明文件")

    step(f"5/5 裁剪（{'跳过' if args.no_prune else '执行'}）")
    if args.no_prune:
        print("    --no-prune：保持原样")
    else:
        prune(lib, dist)

    # --- 汇总
    print("\n" + "=" * 58)
    parts = [("runtime", runtime), ("lib", lib), ("src", src)]
    total = 0
    for name, p in parts:
        if p.is_dir():
            s = _dir_size(p)
            total += s
            print(f"  {name:<10} {_fmt(s):>10}")
    print(f"  {'合计':<10} {_fmt(total):>10}   （{total / 1024 / 1024:,.1f} MiB）")
    print(f"  耗时 {time.perf_counter() - t0:.1f}s")
    print("=" * 58)
    print(f"\n自检：\n  {dist / 'runtime' / 'python.exe'} -m docconv.cli doctor")
    print(f"试跑：\n  \"{dist / 'docconv.bat'}\" doctor")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
