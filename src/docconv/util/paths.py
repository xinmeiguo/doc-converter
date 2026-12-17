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
from collections.abc import Iterable, Iterator, Sequence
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


def _ignored_name(p: Path) -> bool:
    """按**名字**判：隐藏/锁文件、以及名字是虚拟环境/版本库的目录。"""
    if p.name.startswith(IGNORE_PREFIX):
        return True
    return any(part in IGNORE_DIRS for part in p.parts)


def _under_any(p: Path, roots: Sequence[Path]) -> bool:
    """`p` 是否落在某个已解析的排除根之下（纯文本前缀比较，不做 resolve）。

    **为什么不做 `p.resolve()`**：单次约 0.5 ms，2000 个文件就是 1 s 起，
    大目录扫描的主要开销就在这里，而扫描路径本来就是从**已解析的根**长出来的，
    文本前缀已经足够准确。代价：若扫描树里有一层是指向输出目录的符号链接/联接，
    这里不会把它剪掉（旧实现会）——那种布局极少见，换来的是扫描从 10 s 降到毫秒级。
    """
    return any(p == root or root in p.parents for root in roots)


def is_ignored(p: Path, exclude: Iterable[Path] = ()) -> bool:
    """忽略判据：固定目录名、隐藏/锁文件、以及调用方显式排除的根（如输出目录）。

    `exclude` 用**解析后的绝对路径**比较前缀，而不是按名字匹配——
    否则用户有个正经输入目录叫 `out` 就被整棵跳过了。

    外部调用（数量少）走这条精确路径；`expand()` 内部用已解析的根批量判断。
    """
    if _ignored_name(p):
        return True
    roots = [Path(ex).resolve() for ex in exclude]
    if not roots:
        return False
    return _under_any(p if p.is_absolute() else p.resolve(), roots)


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

    **性能**：根与排除目录各只 resolve 一次，扫描期间不再逐文件 `resolve()`
    （实测 2000 个文件的树：10.4 s → 0.20 s，见 notes/perf-2026-12-16.md）。
    目录在 `os.walk` 阶段就剪掉（虚拟环境 / 版本库 / 输出目录），不进则不 stat。
    """
    files: list[Path] = []
    skips: list[Skip] = []
    seen: set[Path] = set()
    excluded = [Path(ex).resolve() for ex in exclude]

    def add_skip(p: Path, reason: str, hint: str = "") -> None:
        # 只有「不能转的条目」才 resolve：数量少，且报告里必须是真实路径
        rp = p.resolve()
        if rp in seen:
            return
        seen.add(rp)
        skips.append(Skip(rp, reason, hint))

    def add_file(p: Path) -> None:
        if p in seen:
            return
        seen.add(p)
        bad = _classify(p)
        if bad is not None:
            skips.append(bad)
            return
        files.append(p)

    for raw in srcs:
        src = Path(raw).resolve()  # 每个输入只解析一次，子路径随之就是规范形式
        if src.is_file():
            # 显式点名的锁文件/隐藏文件：**不转换，但也不静默吞掉**（本模块第一条规定）。
            # `~$x.docx` 是 Word 的 owner file，强行打开只会得到「文件可能已经损坏」。
            if _ignored_name(src):
                add_skip(src, "ignored_file", "Office 锁文件或隐藏文件，不是正文内容")
                continue
            suf = src.suffix.lower()
            if suf in suffixes:
                add_file(src)
            elif suf in near_miss:
                add_skip(src, "legacy_doc", HINT_LEGACY)
            else:
                want = "/".join(sorted(suffixes))
                add_skip(src, "wrong_direction", f"本命令只处理 {want}")
        elif src.is_dir():
            if _ignored_name(src):
                log.debug("忽略目录：%s", src)
                continue
            for p in _walk_files(src, recursive, excluded):
                suf = p.suffix.lower()
                if suf in suffixes:
                    add_file(p)
                elif suf in near_miss:
                    add_skip(p, "legacy_doc", HINT_LEGACY)
        else:
            add_skip(src, "not_found", "路径不存在")

    files.sort(key=lambda p: str(p).lower())
    skips.sort(key=lambda s: str(s.path).lower())
    return files, skips


def _walk_files(root: Path, recursive: bool, excluded: Sequence[Path]) -> Iterator[Path]:
    """产出 `root` 下值得看的文件：**在目录层**剪掉忽略项，而不是逐文件判断。

    `os.walk` 而不是递归 `rglob`：只有它能在下降前改写 `dirnames`，
    于是 `.venv`/`.git`/输出目录整棵不会被遍历，连 stat 都省了。
    """
    if not recursive:
        for entry in root.iterdir():
            if entry.is_file() and not _ignored_name(entry) and not _under_any(entry, excluded):
                yield entry
        return

    for dirpath, dirnames, filenames in os.walk(root):
        base = Path(dirpath)
        # 就地改写 dirnames 才能剪枝（os.walk 的约定）
        dirnames[:] = [
            d for d in dirnames if not _ignored_name(base / d) and not _under_any(base / d, excluded)
        ]
        for name in filenames:
            p = base / name
            if _ignored_name(p) or _under_any(p, excluded):
                continue
            yield p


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
    """`src` 相对 `root` 的路径。两者都已是绝对路径时**不再 resolve**。

    这是每个文件都要走一次的热路径：`expand()` 产出的 src 与 `common_root()`
    产出的 root 都是解析过的，直接 `relative_to` 即可（2000 个文件省约 1 s）。
    只有跨盘符/前缀不匹配时才退回解析后比较。
    """
    if src.is_absolute() and root.is_absolute():
        try:
            return src.relative_to(root)
        except ValueError:
            pass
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
