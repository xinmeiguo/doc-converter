"""后台转换线程（T5.2 / T5.5）。

**为什么用 QThread + moveToThread 而不是 QThread 子类**：任务体是普通函数
（`session.execute`），不需要线程自己的事件循环；用 QObject 承载还能让「停止」
这类请求通过槽调用进来，不必跨线程碰 Qt 对象。

**为什么不在界面线程跑**：一次 20 份转换要 40–60 s，界面会「未响应」并被 Windows
涂成白屏。Word 的 COM 调用自己有专用 STA 线程（`com_word.EngineSession`），
所以这里的 QThread 只是「等结果 + 转发信号」，不承担 COM 的线程亲和性。
"""

from __future__ import annotations

import logging
import threading
import time
from pathlib import Path

from PySide6.QtCore import QObject, Signal, Slot

from .. import session
from ..config import Config
from ..session import Plan

log = logging.getLogger(__name__)


class RunWorker(QObject):
    """跑一个 `Plan`。所有信号都在主线程被接收（跨线程自动排队）。"""

    engine = Signal(str)  # "word" / "wps"
    result = Signal(object)  # JobResult
    finished = Signal(dict)  # summary + 报告路径 + 是否被取消
    failed = Signal(str)  # 整批级别的异常（T5.5：只进结果区，不弹 traceback）

    def __init__(self, plan: Plan, cfg: Config) -> None:
        super().__init__()
        self._plan = plan
        self._cfg = cfg
        self._stop = threading.Event()
        self._t0 = time.perf_counter()

    def request_stop(self) -> None:
        """可从主线程调用：只置标志，真正的中断发生在下一个文件开始前。"""
        self._stop.set()

    @property
    def stopping(self) -> bool:
        return self._stop.is_set()

    def _should_stop(self) -> bool:
        return self._stop.is_set()

    @Slot()
    def run(self) -> None:
        try:
            Path(self._cfg.out_dir).mkdir(parents=True, exist_ok=True)
            results = session.execute(
                self._plan,
                self._cfg,
                on_result=self.result.emit,
                should_stop=self._should_stop,
                on_engine=self.engine.emit,
            )
            json_path, csv_path, summary = session.finalize(self._plan, results, self._cfg)
            self.finished.emit(
                {
                    "summary": summary,
                    "json": str(json_path),
                    "csv": str(csv_path),
                    "elapsed": time.perf_counter() - self._t0,
                    "stopped": self._stop.is_set(),
                }
            )
        except BaseException as exc:  # noqa: BLE001  界面绝不显示 traceback（T5.5）
            log.exception("批处理异常退出")
            self.failed.emit(f"{type(exc).__name__}: {exc}")
