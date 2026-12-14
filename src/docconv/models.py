"""数据契约（对应 design.md §2.2）。

报告层只读这些对象，不回头查文件系统。
"""

from __future__ import annotations

import dataclasses
from dataclasses import dataclass, field
from enum import StrEnum
from pathlib import Path
from typing import Any


class JobKind(StrEnum):
    DOCX2PDF = "docx2pdf"
    PDF2DOCX = "pdf2docx"


class Status(StrEnum):
    OK = "ok"
    FAILED = "failed"
    SKIPPED = "skipped"


class Stage(StrEnum):
    """失败阶段。报告里必须能定位到这一步（purpose.md G4）。"""

    PROBE = "probe"
    OPEN = "open"
    CONVERT = "convert"
    SAVE = "save"
    QC = "qc"


@dataclass(frozen=True)
class Job:
    src: Path
    dst: Path
    kind: JobKind
    rel: Path = Path()
    # 目标名被占用而改成了 `x_1.pdf`（ADR-007）。由规划阶段置位，
    # 质检/报告依赖它写出 `name_collision` 警告——不能只靠日志，批量里没人看日志。
    collision: bool = False

    def __post_init__(self) -> None:
        """强制绝对路径：COM 服务器（WINWORD.EXE）有自己的工作目录，
        相对路径会被它按 C:\\WINDOWS 解析，报「找不到您的文件」——实测踩过。"""
        if not self.src.is_absolute() or not self.dst.is_absolute():
            raise ValueError(f"Job 的 src/dst 必须是绝对路径：src={self.src} dst={self.dst}")

    @property
    def display(self) -> str:
        """报告里展示的名字：优先相对路径，便于定位子目录里的同名文件。"""
        return self.rel.as_posix() if str(self.rel) not in ("", ".") else self.src.name


@dataclass
class JobResult:
    job: Job
    status: Status
    duration_s: float = 0.0
    # "word" | "wps" | "pdf2docx" | "docling" | None（purpose.md G5：不得静默替换引擎）
    engine_used: str | None = None
    metrics: dict[str, float | int | bool] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    error_stage: Stage | None = None
    error_type: str | None = None
    error_message: str | None = None
    # COM 的 hresult（无符号 32 位）。调度层靠它区分「这个文件的问题」和「引擎死了」——
    # 后者可以重建实例后重试，前者重试只会白等一次超时。
    error_code: int | None = None
    reason: str | None = None  # skipped 的原因，如 no_text_layer

    @property
    def ok(self) -> bool:
        return self.status is Status.OK

    def add_warning(self, code: str) -> None:
        """警告码去重：同一 warn 重复追加没有信息量，只会让报告变噪音。"""
        if code not in self.warnings:
            self.warnings.append(code)

    def fail(self, stage: Stage, exc: BaseException) -> JobResult:
        self.status = Status.FAILED
        self.error_stage = stage
        self.error_type = type(exc).__name__
        self.error_message = str(exc)[:800] or repr(exc)[:800]
        code = getattr(exc, "hresult", None)
        if isinstance(code, int):
            self.error_code = code & 0xFFFFFFFF
        return self

    def to_dict(self) -> dict[str, Any]:
        def ser(v: Any) -> Any:
            if isinstance(v, Path):
                # posix 形式：JSON/CSV 跨平台一致，Windows 反斜杠在 JSON 里还要转义
                return v.as_posix()
            if isinstance(v, StrEnum):
                return str(v)
            return v

        d = dataclasses.asdict(self)
        d["job"] = {k: ser(v) for k, v in d["job"].items()}
        d["status"] = str(self.status)
        d["error_stage"] = str(self.error_stage) if self.error_stage else None
        return d
