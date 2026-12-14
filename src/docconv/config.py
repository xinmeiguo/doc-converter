"""配置：内置默认 → config.toml → CLI 参数，三层覆盖顺序固定（design.md §6）。"""

from __future__ import annotations

import tomllib
from dataclasses import dataclass, field, fields
from pathlib import Path


@dataclass
class Config:
    out_dir: Path = Path("out")
    keep_structure: bool = True
    flat: bool = False
    on_conflict: str = "suffix"  # suffix | fail —— 不提供 overwrite（ADR-007）

    engine_docx2pdf: str = "auto"  # auto | word | wps
    engine_pdf2docx: str = "pdf2docx"  # pdf2docx | docling
    pdf2docx_border_tolerance: float = 1.0  # 表格边框连接容差，勿低于 pdf2docx 默认 0.5
    workers: int = 1
    timeout_s: float = 120.0
    update_fields: bool = True
    allow_virtual_printer: bool = True

    qc_enabled: bool = True
    text_min: float = 0.995
    table_min: float = 0.95
    pdf2docx_table_count_min: float = 0.90
    pdf2docx_table_shape_min: float = 0.85

    font_report_missing: bool = True
    log_level: str = "info"

    # 运行时推导，不从 toml 读
    root: Path = field(default_factory=Path)

    @classmethod
    def load(cls, path: Path | None = None) -> Config:
        cfg = cls()
        if path and path.is_file():
            with path.open("rb") as f:
                data = tomllib.load(f)
            _apply_toml(cfg, data)
        return cfg


_FIELD_MAP = {
    ("output", "dir"): "out_dir",
    ("output", "keep_structure"): "keep_structure",
    ("output", "on_conflict"): "on_conflict",
    ("engine", "docx2pdf"): "engine_docx2pdf",
    ("engine", "pdf2docx"): "engine_pdf2docx",
    ("engine", "pdf2docx_border_tolerance"): "pdf2docx_border_tolerance",
    ("engine", "workers"): "workers",
    ("engine", "timeout_s"): "timeout_s",
    ("engine", "allow_virtual_printer"): "allow_virtual_printer",
    ("qc", "enabled"): "qc_enabled",
    ("qc", "text_min"): "text_min",
    ("qc", "table_min"): "table_min",
    ("qc", "pdf2docx_table_count_min"): "pdf2docx_table_count_min",
    ("qc", "pdf2docx_table_shape_min"): "pdf2docx_table_shape_min",
    ("fonts", "report_missing"): "font_report_missing",
    ("log", "level"): "log_level",
}


def _apply_toml(cfg: Config, data: dict) -> None:
    """未知键直接报错，不静默忽略 —— 拼错一个键却以为配置生效是最坏的情况。"""
    known = {f.name for f in fields(Config)}
    for section, values in data.items():
        if not isinstance(values, dict):
            continue
        for key, val in values.items():
            attr = _FIELD_MAP.get((section, key))
            if attr is None or attr not in known:
                raise ValueError(f"config.toml 存在未知配置项：[{section}] {key}")
            if attr == "out_dir":
                val = Path(val)
            setattr(cfg, attr, val)
