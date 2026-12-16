"""配置：内置默认 → config.toml → CLI 参数，三层覆盖顺序固定（design.md §6）。

**读不到配置文件不算错，写错了才算**：

- 默认路径 `./config.toml` 不存在 → 全部走内置默认（绿色版删掉该文件即可）；
- 显式 `--config` 指的文件不存在 → 报错，不静默退回默认值；
- 未知键、非法取值、写在 `[section]` 之外的键 → 一律报错。

后两条是刻意的：拼错一个键却以为配置生效，比程序直接拒绝启动糟得多。
"""

from __future__ import annotations

import logging
import tomllib
from dataclasses import dataclass, fields
from pathlib import Path

log = logging.getLogger(__name__)

# 默认配置文件：相对当前工作目录。绿色版的 docconv.bat 会先 `cd /d "%~dp0"`，
# 所以落点就是程序目录本身（design.md §6）。GUI 与 CLI 走同一条规则。
DEFAULT_CONFIG = Path("config.toml")

# 枚举型配置的合法取值：写错一个字母 → 立即报错，而不是悄悄退回默认
_ENUMS: dict[str, tuple[str, ...]] = {
    "engine_docx2pdf": ("auto", "word", "wps"),
    "engine_pdf2docx": ("pdf2docx", "docling"),
    "on_conflict": ("suffix", "fail"),
    "log_level": ("debug", "info", "warning", "error"),
}

# 比率型配置的合法区间（0, 1]
_RATIOS = (
    "text_min",
    "table_min",
    "pdf2docx_big_table_min",
    "pdf2docx_table_shape_min",
)


@dataclass
class Config:
    out_dir: Path = Path("out")
    # 目录结构：`flat` 是命令行 `--flat` 的落点；config.toml 里的
    # `[output] keep_structure = false` 会映射到这里（反义），只保留一个真源。
    flat: bool = False
    on_conflict: str = "suffix"  # suffix：重名加 _1/_2；fail：重名记跳过 —— 都不覆盖（ADR-007）

    engine_docx2pdf: str = "auto"  # auto | word | wps
    engine_pdf2docx: str = "pdf2docx"  # pdf2docx | docling
    pdf2docx_border_tolerance: float = 1.0  # 表格边框连接容差，勿低于 pdf2docx 默认 0.5
    workers: int = 1
    timeout_s: float = 120.0
    update_fields: bool = True
    # 保留键：ADR-011 的「导出失败后转打印」降级尚未实现，读到时告警忽略（见 _RESERVED）
    allow_virtual_printer: bool = True

    qc_enabled: bool = True
    text_min: float = 0.995
    table_min: float = 0.95
    # 大表（行数 ≥5）数量比。个数比不作门槛：PDF 侧碎片化会让它天然偏低（见 design.md §7.2）
    pdf2docx_big_table_min: float = 0.90
    pdf2docx_table_shape_min: float = 0.85

    font_report_missing: bool = True
    log_level: str = "info"

    @classmethod
    def load(cls, path: Path | str | None = None) -> Config:
        """读配置。`path` 为空时读当前目录的 `config.toml`（design.md §6 的默认路径）。

        默认文件缺失是正常的（全部走内置默认）；但**显式指定的文件缺失必须报错**——
        否则「我明明写了 --config」和「配置没生效」之间永远没有信号。
        """
        cfg = cls()
        explicit = path is not None
        target = Path(path) if explicit else DEFAULT_CONFIG

        if explicit and not target.is_file():
            raise ValueError(f"指定的配置文件不存在：{target}")
        if target.is_file():
            try:
                with target.open("rb") as f:
                    data = tomllib.load(f)
            except tomllib.TOMLDecodeError as exc:
                raise ValueError(f"配置文件不是合法 TOML：{target}（{exc}）") from exc
            except OSError as exc:
                raise ValueError(f"配置文件读取失败：{target}（{exc}）") from exc
            _apply_toml(cfg, data)
            log.debug("已加载配置：%s", target.resolve())
        cfg.validate()
        return cfg

    def validate(self) -> None:
        """取值校验。只查「写错了会静默降级或静默无效」的项。"""
        for name, allowed in _ENUMS.items():
            val = getattr(self, name)
            if val not in allowed:
                raise ValueError(f"配置项 {name} 取值非法：{val!r}（可选 {' | '.join(allowed)}）")
        if not isinstance(self.workers, int) or isinstance(self.workers, bool) or self.workers < 1:
            raise ValueError(f"配置项 workers 必须是 ≥1 的整数，当前为 {self.workers!r}")
        if not isinstance(self.timeout_s, (int, float)) or self.timeout_s <= 0:
            raise ValueError(f"配置项 timeout_s 必须是大于 0 的秒数，当前为 {self.timeout_s!r}")
        for name in _RATIOS:
            val = getattr(self, name)
            if not isinstance(val, (int, float)) or isinstance(val, bool) or not 0 < val <= 1:
                raise ValueError(f"配置项 {name} 必须是 (0, 1] 之间的比例，当前为 {val!r}")


_FIELD_MAP = {
    ("output", "dir"): "out_dir",
    ("output", "on_conflict"): "on_conflict",
    ("engine", "docx2pdf"): "engine_docx2pdf",
    ("engine", "pdf2docx"): "engine_pdf2docx",
    ("engine", "pdf2docx_border_tolerance"): "pdf2docx_border_tolerance",
    ("engine", "workers"): "workers",
    ("engine", "timeout_s"): "timeout_s",
    ("qc", "enabled"): "qc_enabled",
    ("qc", "text_min"): "text_min",
    ("qc", "table_min"): "table_min",
    ("qc", "pdf2docx_big_table_min"): "pdf2docx_big_table_min",
    ("qc", "pdf2docx_table_shape_min"): "pdf2docx_table_shape_min",
    ("fonts", "report_missing"): "font_report_missing",
    ("log", "level"): "log_level",
}

# 认得但**尚未实现**的键：写进 toml 会明确告警，而不是当没看见（那才是真正的静默失败）
_RESERVED = {
    ("engine", "allow_virtual_printer"): "ADR-011 的虚拟打印机降级尚未实现",
}

# **改过名的键**：报错而不是当「未知键」——否则升级后只看到一句「未知配置项」，
# 根本不知道该怎么改。这里给出一句能照做的提示。
_RENAMED = {
    ("qc", "pdf2docx_table_count_min"): (
        "[qc] pdf2docx_table_count_min 已废弃：表格个数比不再作门槛"
        "（PDF 侧检测碎片化会让它天然偏低，见 design.md §7.2），"
        "请改用 [qc] pdf2docx_big_table_min = 0.90（大表数量比，行数 ≥5）"
    ),
}


def _apply_toml(cfg: Config, data: dict) -> None:
    """未知键直接报错，不静默忽略 —— 拼错一个键却以为配置生效是最坏的情况。"""
    known = {f.name for f in fields(Config)}
    for section, values in data.items():
        if not isinstance(values, dict):
            # 例如把 `dir = "out"` 写在文件顶层：静默跳过等于让这份配置「半生效」
            raise ValueError(f"config.toml 的 {section!r} 不是配置段；配置项必须写在 [section] 下")
        for key, val in values.items():
            if (section, key) in _RESERVED:
                log.warning(
                    "config.toml 的 [%s] %s 尚未实现（%s），本次运行不生效",
                    section, key, _RESERVED[(section, key)],
                )
                continue
            if (section, key) in _RENAMED:
                raise ValueError(_RENAMED[(section, key)])
            if (section, key) == ("output", "keep_structure"):
                # 反义映射：`keep_structure = false` 等价于命令行 `--flat`，内部只留 `flat` 一个真源
                if not isinstance(val, bool):
                    raise ValueError(f"配置项 keep_structure 必须是 true/false，当前为 {val!r}")
                cfg.flat = not val
                continue
            attr = _FIELD_MAP.get((section, key))
            if attr is None or attr not in known:
                raise ValueError(f"config.toml 存在未知配置项：[{section}] {key}")
            if attr == "out_dir":
                if not isinstance(val, str) or not val.strip():
                    raise ValueError(f"配置项 out_dir 必须是非空字符串，当前为 {val!r}")
                val = Path(val)
            setattr(cfg, attr, val)
