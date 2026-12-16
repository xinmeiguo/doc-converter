"""路径与输入展开（design.md §4.1 / §4.2）。

两条硬规矩，M4 验收直接测它们：

1. **不静默丢弃**。展开阶段遇到的每一种「不能转」的情况都要变成一条 `Skip`，
   最终进报告。只是 `log.warning` 一句，用户在大批量里永远看不到。
2. **同一批内不撞名**。`plan_dst` 只管「磁盘上已存在」，同批两个 `a/x.docx`、`b/x.docx`
   在 `--flat` 下会算出同一个目标路径——两条任务写同一个文件，后者覆盖前者。
   所以调用方要传 `taken` 做内存占位。
"""

from __future__ import annotations

import logging
import os
from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path

log = logging.getLogger(__name__)

# 固定忽略的目录名：工具自身产物、虚拟环境、版本库
IGNORE_DIRS = {".venv", "venv", ".git", "__pycache__", ".workbuddy", "node_modules"}
# Office 锁文件（~$xxx.docx）与隐藏文件
IGNORE_PREFIX = ("~$", ".")

# python-docx 能解析、质检能读的格式
DOCX_SUFFIXES = {".docx", ".docm"}
PDF_SUFFIXES = {".pdf"}
# Word 能打开、但本工具**不承诺**保真（质检读不了）的格式 → 跳过并说明
NEAR_MISS = {".doc", ".dot", ".dotx", ".wps", ".wpt", ".rtf", ".odt", ".mht"}

HINT_LEGACY = "请先在 Word / WPS 里另存为 .docx 再转换"


@dataclass(frozen=True)
class Skip:
    """一条「展开到了但不能转」的输入。`reason` 进报告，`hint` 进备注列。"""

    path: Path
    reason: str
    hint: str = ""


def is_ignored(p: Path, exclude: Iterable[Path] = ()) -> bool:
    """忽略判据：固定目录名、隐藏/锁文件、以及调用方显式排除的根（如输出目录）。

    `exclude` 用**解析后的绝对路径**比较前缀，而不是按名字匹配——
    否则用户有个正经输入目录叫 `out` 就被整棵跳过了。
    """
    if p.name.startswith(IGNORE_PREFIX):
        return True
    if any(part in IGNORE_DIRS for part in p.parts):
        return True
    if exclude:
        rp = p.resolve()
        for ex in exclude:
            ex = Path(ex).resolve()
            if rp == ex or ex in rp.parents:
                return True
    return False


def _classify(p: Path) -> Skip | None:
    """按文件本身的事实判定是否可转。返回 None 表示可转。"""
    try:
        size = p.stat().st_size
    except OSError as exc:
        return Skip(p, "unreadable", f"无法读取文件属性：{exc}")
    if size == 0:
        return Skip(p, "empty_file", "0 字节，没有可转换的内容")
    return None


def expand(
    srcs: list[Path],
    *,
    suffixes: set[str],
    recursive: bool = False,
    exclude: Iterable[Path] = (),
    near_miss: set[str] | frozenset[str] = frozenset(),
) -> tuple[list[Path], list[Skip]]:
    """展开输入为「可转文件」与「不可转条目」两摞，两者都去重、有序。

    - 显式文件参数：扩展名不在 `suffixes` 里也要有一条 Skip（`wrong_direction` 或 `legacy_doc`），
      这是用户直接点名要转的文件，静默忽略最让人困惑。
    - 目录扫描：只收 `suffixes` 与 `near_miss`；其它扩展名（比如混在里面的 .xlsx）不生成 Skip，
      否则一个共享盘目录会刷出几百条无关条目。
    """
    files: list[Path] = []
    skips: list[Skip] = []
    seen: set[Path] = set()

    def add_skip(p: Path, reason: str, hint: str = "") -> None:
        rp = p.resolve()
        if rp in seen:
            return
        seen.add(rp)
        skips.append(Skip(rp, reason, hint))

    def add_file(p: Path) -> None:
        rp = p.resolve()
        if rp in seen:
            return
        seen.add(rp)
        if is_ignored(p, exclude):
            log.debug("忽略：%s", p)
            return
        bad = _classify(p)
        if bad is not None:
            skips.append(bad)
            return
        files.append(rp)

    for src in srcs:
        src = Path(src)
        if src.is_file():
            suf = src.suffix.lower()
            if suf in suffixes:
                add_file(src)
            elif suf in near_miss:
                add_skip(src, "legacy_doc", HINT_LEGACY)
            else:
                want = "/".join(sorted(suffixes))
                add_skip(src, "wrong_direction", f"本命令只处理 {want}")
        elif src.is_dir():
            it = src.rglob("*") if recursive else src.iterdir()
            for p in sorted(it):
                if not p.is_file():
                    continue
                suf = p.suffix.lower()
                if suf in suffixes:
                    add_file(p)
                elif suf in near_miss and not is_ignored(p, exclude):
                    add_skip(p, "legacy_doc", HINT_LEGACY)
        else:
            add_skip(src, "not_found", "路径不存在")

    files.sort(key=lambda p: str(p).lower())
    skips.sort(key=lambda s: str(s.path).lower())
    return files, skips


def common_root(srcs: list[Path]) -> Path:
    """多个输入取最深的公共父目录，用于保持相对结构。

    单个目录输入 → 该目录；单个文件输入 → 其父目录。
    """
    if not srcs:
        return Path(".")
    dirs = [p if p.is_dir() else p.parent for p in srcs]
    try:
        common = Path(os.path.commonpath([str(d.resolve()) for d in dirs]))
    except ValueError:  # 跨盘符（C:\ 与 D:\）没有公共路径
        common = dirs[0].resolve()
    return common


def relative_of(src: Path, root: Path) -> Path:
    try:
        return src.resolve().relative_to(root.resolve())
    except ValueError:
        return Path(src.name)


def plan_dst(
    src: Path,
    root: Path,
    out_dir: Path,
    suffix: str,
    flat: bool = False,
    taken: set[Path] | None = None,
    fail_on_conflict: bool = False,
) -> tuple[Path, bool]:
    """输出路径：默认保持相对结构；`flat` 展平。

    冲突策略 ADR-007：追加 `_1`、`_2`，**从不覆盖**。返回 `(dst, 是否改名)`。
    `taken` 是本批已占用的目标集合——同批重名必须算冲突，不能只看磁盘。
    `fail_on_conflict=True` 时改名这一步也省掉，原样报冲突，由调用方记成跳过。
    """
    rel = Path(src.stem + suffix) if flat else relative_of(src, root).with_suffix(suffix)
    return reserve(out_dir / rel, taken, fail_on_conflict=fail_on_conflict)


def reserve(
    dst: Path, taken: set[Path] | None = None, *, fail_on_conflict: bool = False
) -> tuple[Path, bool]:
    """为 `dst` 找一个未被占用（磁盘 + 内存）的路径。

    `fail_on_conflict=True`（对应 `on_conflict = "fail"`）时**不改名、也不占位**：
    原样返回 `(dst, True)`，交给调用方把这份输入记成 `skipped/name_conflict`。
    宁可少转一份并说清楚，也不悄悄改掉用户预期的产物名（ADR-007）。
    """
    if taken is None:
        taken = set()
    if dst.exists() or dst in taken:
        if fail_on_conflict:
            return dst, True
        i = 0
        cand = dst
        while cand.exists() or cand in taken:
            i += 1
            cand = dst.with_name(f"{dst.stem}_{i}{dst.suffix}")
        taken.add(cand)
        return cand, True
    taken.add(dst)
    return dst, False


def next_available(dst: Path) -> Path:
    """只查磁盘的单次版本（保留给不需要批次占位的调用方）。"""
    return reserve(dst)[0]


def ensure_parent(p: Path) -> None:
    p.parent.mkdir(parents=True, exist_ok=True)
