"""COM 引擎的生命周期、身份校验与任务执行（专用线程 + 超时 + 重建）。

依据 design.md：
- ADR-002  按 CLSID 直连，禁止依赖 ProgID；身份判据只用 Path
- ADR-008  COM 是 STA，实例不跨线程共享；并行只能靠多进程（M4）
- ADR-013  统一 late binding（dynamic.Dispatch），不生成 gen_py 缓存
- §9.4     退出有延迟、偶发残留 → 进程差集清理兜底

为什么要专用线程：COM STA 的实例只能被「创建它的线程」驱动。主线程若直接
持有实例，就无法对单文件设超时（`future.result(timeout)` 只能放弃等待，
不能打断调用）。因此把实例关进一个 worker 线程，主线程用队列投递 + 带超时等待，
超时即弃用整个 worker 并清理进程。
"""

from __future__ import annotations

import contextlib
import logging
import queue
import threading
import time
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

import pythoncom
import pywintypes
import win32com.client.dynamic

from ..util import procs

log = logging.getLogger(__name__)

# Microsoft Word 的 CLSID。
# HKLM\SOFTWARE\Classes\CLSID\{...}\LocalServer32 指向真 WINWORD.EXE；
# 而 ProgID "Word.Application" 已被 WPS 写入 HKCU 覆盖（design.md §0）。
WORD_CLSID = "{000209FF-0000-0000-C000-000000000046}"

# WPS 自己的 ProgID（实测 2026-12-09 存在，注册在 HKCU\Software\Classes 下）。
# CLSID={000209FF-0000-4b30-A977-D214852036FF}。降级必须用它：
# ProgID "Word.Application" 的指向不确定（可能 Word 也可能 WPS），不可作为降级目标。
WPS_PROGID = "KWps.Application"

# Word VBA 枚举常量。手写常量而不引类型库，避免 late binding 下类型库缺失。
WD_ALERTS_NONE = 0
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
WD_EXPORT_FORMAT_PDF = 17
WD_EXPORT_OPTIMIZE_FOR_PRINT = 0
WD_EXPORT_ALL_DOCUMENT = 0
WD_EXPORT_DOCUMENT_CONTENT = 0
WD_EXPORT_CREATE_HEADING_BOOKMARKS = 1
WD_STATISTIC_PAGES = 2


class EngineError(RuntimeError):
    """引擎不可用（未安装 / 初始化失败 / 已弃用）。"""


class EngineTimeout(EngineError):  # noqa: N818 —— 调用方按「超时」而不是「引擎错误」分支处理
    """单文件转换超时（default 120s）。"""


# 「引擎没了」而不是「这个文件有问题」的 HRESULT。区分二者的价值：
# 前者重建实例后重试能救回来，后者重试只是白等一次超时。
# 实测（2026-12-10，100 份并行批处理）：Word 会在批次中途自行退出——
# 上一次调用还成功，下一次 `Documents.Open` 就报 0x800706BA，导出中途则报 0x800706BE。
DEAD_HRESULTS = frozenset(
    {
        0x800706BE,  # RPC_S_CALL_FAILED        远程过程调用失败
        0x800706BA,  # RPC_S_SERVER_UNAVAILABLE RPC 服务器不可用
        0x800706BF,  # RPC_S_CALL_FAILED_DNE    调用失败且未执行
        0x80010108,  # RPC_E_DISCONNECTED       对象与客户端断开
        0x80010007,  # RPC_E_SERVER_DIED        服务端已死
        0x8001010E,  # RPC_E_WRONG_THREAD       （跨套间误用，实例同样不可再用）
    }
)


def is_engine_dead(exc_or_code: BaseException | int | None) -> bool:
    """这个错误是不是「引擎实例没了」。沿着 `__cause__` 链找 hresult。"""
    if isinstance(exc_or_code, int):
        return (exc_or_code & 0xFFFFFFFF) in DEAD_HRESULTS
    cur: BaseException | None = exc_or_code  # type: ignore[assignment]
    for _ in range(5):
        if cur is None:
            return False
        h = getattr(cur, "hresult", None)
        if isinstance(h, int) and (h & 0xFFFFFFFF) in DEAD_HRESULTS:
            return True
        cur = cur.__cause__ or cur.__context__
    return False


@dataclass(frozen=True)
class EngineInfo:
    kind: str  # "word" | "wps" | "unknown"
    path: str
    version: str
    build: str

    @property
    def usable(self) -> bool:
        return self.kind in ("word", "wps")


def identify(app) -> EngineInfo:
    """按 Path 判定实际接管者。

    禁止用 Name 判定：WPS 自报 Name 也是 "Microsoft Word"（design.md §0 实测）。
    """
    path = str(getattr(app, "Path", "") or "")
    low = path.lower()
    if "microsoft office" in low or "winword" in low:
        kind = "word"
    elif "kingsoft" in low or "wps" in low:
        kind = "wps"
    else:
        kind = "unknown"
    return EngineInfo(
        kind=kind,
        path=path,
        version=str(getattr(app, "Version", "") or ""),
        build=str(getattr(app, "Build", "") or ""),
    )


def _instantiate(target: str):
    """强制创建**独立进程**的实例。

    `win32com.client.Dispatch(CLSID)` 会附着到已在运行的 Word：实测连续两次调用拿到
    同一个 PID（42184）。后果不只是"没并行"——`--workers 2` 的两个 worker 共用同一个
    STA 实例，导出被 Word 内部串行化；更糟的是一个 worker 收尾时的 PID 差集清理会把
    另一个正在用的 Word 杀掉，对方拿到 0x800706BE（RPC_S_CALL_FAILED，实测复现）。

    `CoCreateInstance` 直接请求类厂，每次都是新进程（实测三次调用得到三个 PID）。
    代价是每个会话必付一次 Word 冷启动——`--workers 1` 时整批只付一次，可接受；
    换来的是「绝不碰用户自己开着的 Word」这一条从"靠 PID 差集兜底"变成"根本不共享"。
    """
    if not target.startswith("{"):
        # ProgID -> CLSID：pywin32 312 的 pythoncom 已无 CLSIDFromProgID
        # （实测 AttributeError），pywintypes.IID 仍接受 ProgID 并返回 GUID 字符串。
        target = str(pywintypes.IID(target))
    ole = pythoncom.CoCreateInstance(
        pywintypes.IID(target), None, pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch
    )
    return win32com.client.dynamic.Dispatch(ole)


def new_app(prefer: str = "auto") -> tuple[Any, list[str]]:
    """按 CLSID 拿真 Word，失败则明确降级到 WPS 的独立 ProgID。

    prefer: "auto" | "word" | "wps"
    返回 (app, 尝试过程中的错误列表)。

    降级链每一步都是确定的：
      1. CLSID {000209FF-0000-0000-C000-...}  -> 真 Word
      2. KWps.Application                     -> WPS
    不使用 "Word.Application"：它的指向随调用方式和 WPS 运行状态变化（design.md §0）。
    """
    if prefer == "wps":
        return _instantiate(WPS_PROGID), []

    errors: list[str] = []
    try:
        return _instantiate(WORD_CLSID), errors
    except Exception as exc:
        errors.append(f"clsid {WORD_CLSID}: {type(exc).__name__}: {exc}")
        if prefer == "word":
            raise EngineError("CLSID 直连 Word 失败：" + errors[-1]) from exc

    try:
        return _instantiate(WPS_PROGID), errors
    except Exception as exc:
        errors.append(f"progid {WPS_PROGID}: {type(exc).__name__}: {exc}")
        raise EngineError("无法启动 Word/WPS COM 实例：" + " | ".join(errors)) from exc


def apply_guards(app) -> None:
    """必设开关。否则会弹窗卡死或执行宏（design.md §3.1）。"""
    app.Visible = False
    app.DisplayAlerts = WD_ALERTS_NONE
    try:
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
    except Exception:  # noqa: BLE001  部分 WPS 版本无此属性
        log.debug("AutomationSecurity 设置失败，已忽略")


@contextlib.contextmanager
def word_app(prefer: str = "auto"):
    """一次性用途（doctor / 探针）：STA 初始化 + 实例化 + 身份校验 + 保证退出。

    批量转换请用 EngineSession：这里每次都要付 1.5–3 s 冷启动。
    """
    pythoncom.CoInitialize()
    pre = procs.snapshot()
    owned: set[int] = set()
    app = None
    try:
        app, errors = new_app(prefer)
        owned = {p for p in procs.snapshot() if p not in pre}
        if errors:
            log.debug("CLSID 直连失败，已降级：%s", " | ".join(errors))
        apply_guards(app)
        info = identify(app)
        if not info.usable:
            raise EngineError(f"无法识别的 COM 引擎，Path={info.path!r}")
        yield app, info
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:  # noqa: BLE001
                log.debug("Quit 失败，已忽略")
        pythoncom.CoUninitialize()
        alive = procs.snapshot()
        procs.terminate([p for p in owned if p in alive])


# COM 代理泄漏池：**故意**不析构，直到进程退出。
# 原因见 `_loop` 的 finally：Word 在最后一个文档关闭后会自行退出（automation 启动的实例），
# 此时再 Release 代理就是向已死服务端发 RPC，触发 0x800706be。
# 一个会话只泄漏 1 个 Application 代理（几十字节），换掉一类必现的崩溃，值得。
_LEAKED: list = []


class EngineSession:
    """专用线程持有 COM 实例，主线程投递任务并带超时等待。

    用法：
        with EngineSession("auto", timeout_s=120) as s:
            result = s.call(fn, arg1, arg2)     # fn(app, arg1, arg2)
    """

    def __init__(self, prefer: str = "auto", timeout_s: float = 120.0, start_timeout_s: float = 90.0):
        self._prefer = prefer
        self._timeout_s = timeout_s
        self._start_timeout_s = start_timeout_s
        self._q: queue.Queue[Any] = queue.Queue()
        self._thread: threading.Thread | None = None
        self._ready = threading.Event()
        # 本会话**自己创建**的宿主进程 PID。不是「基线差集」——多进程下那个判据会
        # 把别的 worker 拉起的 Word 算进来，收尾时误杀，对方当场报坏代理（实测踩过）。
        self._owned: set[int] = set()
        self._info: EngineInfo | None = None
        self._init_error: BaseException | None = None
        self._dead = False

    # —— 生命周期 ——
    def start(self) -> EngineInfo:
        if self._thread is not None:
            raise EngineError("EngineSession 不能重复 start")
        self._thread = threading.Thread(target=self._loop, name="docconv-com", daemon=True)
        self._thread.start()
        if not self._ready.wait(self._start_timeout_s):
            self.abort()
            raise EngineError(f"COM 引擎初始化超时（{self._start_timeout_s:.0f}s）")
        if self._init_error is not None:
            raise EngineError(f"COM 引擎初始化失败：{type(self._init_error).__name__}: {self._init_error}")
        assert self._info is not None
        return self._info

    @property
    def info(self) -> EngineInfo:
        if self._info is None:
            raise EngineError("引擎尚未初始化")
        return self._info

    @property
    def alive(self) -> bool:
        return not self._dead and self._thread is not None and self._thread.is_alive()

    def call(self, fn: Callable[..., Any], *args: Any, timeout: float | None = None, **kwargs: Any) -> Any:
        """在 worker 线程执行 fn(app, *args, **kwargs)。

        超时抛 EngineTimeout；此后本 session 不可再用，调用方必须 abort() 并重建实例。
        """
        if self._dead or self._thread is None or not self._thread.is_alive():
            raise EngineError("引擎会话已失效，需重建")

        box: dict[str, Any] = {"event": threading.Event()}
        self._q.put((fn, args, kwargs, box))
        limit = self._timeout_s if timeout is None else timeout
        if not box["event"].wait(limit):
            raise EngineTimeout(f"单文件超时（{limit:g}s），已弃用当前实例")
        if "error" in box:
            raise box["error"]
        return box.get("value")

    def healthy(self) -> bool:
        """探一下实例还在不在（一次 `Version` 往返，约 2 ms）。

        为什么值得每文件探一次：Word 会在批次中途自行退出，而上一次调用还是成功的。
        不探的话，下一个文件会在 `Documents.Open` 撞 0x800706BA，白白浪费一次
        「打开→失败→判定」，还要靠重试兜底；探一下就能提前无痛重建。
        """
        if not self.alive:
            return False
        try:
            self.call(lambda app: str(app.Version), timeout=15.0)
            return True
        except Exception as exc:  # noqa: BLE001  探针失败一律按「不健康」处理
            log.debug("引擎探针失败：%s", exc)
            return False

    def stop(self, grace_s: float = 3.0) -> None:
        """正常收尾：请求线程退出 → 宽限 → 结束本会话创建的宿主进程。"""
        if self._thread is not None and self._thread.is_alive():
            self._q.put(None)
            self._thread.join(timeout=10.0)
        if grace_s > 0:
            time.sleep(grace_s)  # Quit 有延迟（§9.4 实测 1/3 概率 0.5s 内仍可见）
        self._shutdown_owned()
        self._dead = True

    def abort(self, reason: str = "") -> None:
        """异常收尾：强制结束本会话创建的宿主进程，让卡住的 COM 调用返回。

        只动自己创建的那些，不碰用户开着的 Word，也不碰其它 worker 的实例。
        """
        self._dead = True
        killed = self._shutdown_owned()
        if self._thread is not None and self._thread.is_alive():
            self._q.put(None)
            self._thread.join(timeout=5.0)
        log.warning("引擎会话已中止%s（清理 PID：%s）", f"：{reason}" if reason else "", killed)

    def _shutdown_owned(self) -> list[int]:
        """结束本会话创建的、且仍然活着的宿主进程。"""
        if not self._owned:
            return []
        alive = procs.snapshot()
        targets = [p for p in self._owned if p in alive]
        self._owned -= set(targets)
        return procs.terminate(targets) if targets else []

    def __enter__(self) -> EngineSession:
        self.start()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        if exc_type is not None:
            self.abort(f"{exc_type.__name__}: {exc}")
        else:
            self.stop()

    # —— worker ——
    def _loop(self) -> None:
        pythoncom.CoInitialize()
        app = None
        try:
            try:
                pre = procs.snapshot()
                app, errors = new_app(self._prefer)
                # 只认「这一次实例化新增的 PID」：并发时基线里没有别人的 Word，
                # 用差集会把别人的算成自己的，收尾误杀（见 procs 模块注释）。
                self._owned |= {p for p in procs.snapshot() if p not in pre}
                if errors:
                    log.debug("CLSID 直连失败，已降级：%s", " | ".join(errors))
                apply_guards(app)
                self._info = identify(app)
                if not self._info.usable:
                    raise EngineError(f"无法识别的 COM 引擎，Path={self._info.path!r}")
                log.info("引擎：%s v%s（%s）", self._info.kind, self._info.version, self._info.path)
            except BaseException as exc:  # noqa: BLE001
                self._init_error = exc
                return
            finally:
                self._ready.set()

            while True:
                item = self._q.get()
                if item is None:
                    break
                fn, args, kwargs, box = item
                try:
                    box["value"] = fn(app, *args, **kwargs)
                except BaseException as exc:  # noqa: BLE001  异常要原样交给主线程判定
                    box["error"] = exc
                finally:
                    box["event"].set()
        finally:
            # 不调用 app.Quit()，也不释放代理，见模块级 `_LEAKED` 的说明：
            # automation 启动的 Word 在最后一个文档关闭后会自行退出，
            # 此后任何收尾 RPC（Release / Quit / CoUninitialize）都会触发
            # 0x800706be（RPC_S_CALL_FAILED）。这个 SEH 异常 `try/except` 接不住，
            # 会以「Windows fatal exception」刷屏（实测：三种写法都能复现）。
            # 代理交给 `_LEAKED` 持有到进程退出；Word 进程由 stop()/abort() 的差集清理结束。
            if app is not None:
                _LEAKED.append(app)
