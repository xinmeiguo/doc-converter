"""字体：docx 声明字体收集、名称映射、缺失比对（ADR-010 修订、§7.0 坑 4）。

三个事实决定了本模块的形状，全部来自 2026-12-09 实测（notes/fonts.md）：
  1. docx 里写的是「声明名」（宋体、微软雅黑），PDF 里是「PostScript 名」（SimSun、MicrosoftYaHei）。
  2. 缺失字体被 Word **静默替换**为宋体，不做栅格化，`BitmapMissingFonts` 不生效。
  3. `FontNames` 里登记 ≠ 排版能用（Minion Pro 落到 Calibri）。

因此：缺失检测只能以 `Application.FontNames` 为准，且必须在转换前做。
"""

from __future__ import annotations

import logging
import zipfile
from collections import Counter
from pathlib import Path

from lxml import etree

log = logging.getLogger(__name__)

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 中文字体声明名 → PDF 内 PostScript 名（同族多写法一并列）
PS_MAP: dict[str, set[str]] = {
    "宋体": {"simsun"},
    "新宋体": {"nsimsun"},
    "黑体": {"simhei"},
    "微软雅黑": {"microsoftyahei", "microsoftyahei-bold"},
    "仿宋": {"fangsong"},
    "楷体": {"kaiti"},
    "华文细黑": {"stxihei"},
    "华文宋体": {"stsong"},
    "华文楷体": {"stkaiti"},
    "等线": {"dengxian"},
    "方正书宋": {"fzshusong"},
    "方正黑体": {"fzhei"},
}

# 拉丁字体 → PostScript 名（去空格、去连字符、小写后比对）
LATIN_PS_MAP: dict[str, set[str]] = {
    "times new roman": {"timesnewromanpsmt", "timesnewromanps-boldmt", "timesnewromanps-italicmt"},
    "arial": {"arialmt", "arial-boldmt", "arial-italicmt"},
    "calibri": {"calibri", "calibri-bold", "calibri-italic"},
    "segoe ui": {"segoeui", "segoeui-bold"},
    "cambria": {"cambria", "cambria-bold"},
    "garamond": {"garamond", "garamond-bold"},
    "courier new": {"couriernewpsmt", "couriernewps-boldmt"},
    "verdana": {"verdana", "verdana-bold"},
    "georgia": {"georgia", "georgia-bold"},
}

# 常见回退字形：缺失字体几乎总是落到这些上面（用于质检时识别「被替换」）
FALLBACK_GLYPHS = {"simsun", "calibri", "cambria", "msgothic", "microsoftyahei"}

# 引擎身份 → 字体列表。进程内复用；多进程时各 worker 各缓存一份（仍比每文件重算省得多）
_FONT_CACHE: dict[str, frozenset[str]] = {}


def _norm(name: str) -> str:
    return name.strip().lstrip("@").lower().replace(" ", "").replace("-", "")


def to_ps_names(declared: str) -> set[str]:
    """声明名 → 可能的 PostScript 名集合（规范化后）。质检比对用。"""
    key = declared.strip()
    if key in PS_MAP:
        return PS_MAP[key]
    lower = key.lower()
    if lower in LATIN_PS_MAP:
        return LATIN_PS_MAP[lower]
    return {_norm(key)}


def _style_ids_used(doc_root) -> set[str]:
    """文档实际引用到的样式 id（pStyle / rStyle / tblStyle）。"""
    used: set[str] = set()
    for el in doc_root.iter():
        for attr in ("pStyle", "rStyle", "tblStyle"):
            val = el.get(f"{W}{attr}")
            if val:
                used.add(val)
    return used


def _style_fonts(styles_root, used: set[str]) -> list[str]:
    """只在「被引用样式」及其 basedOn 链上取字体。

    为什么要过滤：python-docx 的默认模板里定义了一批未被使用的样式
    （如 HTML Preformatted 用 Courier），全量扫描会把根本没进正文的字体
    报成 missing_font —— 实测踩过，误报会让使用者去装无用字体。
    """
    by_id: dict[str, object] = {}
    for st in styles_root.iter(f"{W}style"):
        sid = st.get(f"{W}styleId")
        if sid:
            by_id[sid] = st

    found: list[str] = []
    seen: set[str] = set()
    stack = list(used)
    while stack:
        sid = stack.pop()
        if sid in seen or sid not in by_id:
            continue
        seen.add(sid)
        st = by_id[sid]
        for rf in st.iter(f"{W}rFonts"):
            for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
                val = rf.get(f"{W}{attr}")
                if val and val.strip():
                    found.append(val.strip())
        based = st.find(f"{W}basedOn")
        if based is not None and based.get(f"{W}val"):
            stack.append(str(based.get(f"{W}val")))
    return found


A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _theme_fonts(z: zipfile.ZipFile, names: set[str]) -> list[str]:
    """主题字体：模板化文档（企业模板、GMP 验证模板）普遍不写 rFonts，只引用主题。

    主题里 `typeface` 为空表示「用系统默认」（东亚文字即宋体），无需检查；
    因此只收非空项。这一条不实现，字体预检对主题化文档会完全失效。
    """
    part = "word/theme/theme1.xml"
    if part not in names:
        return []
    try:
        root = etree.fromstring(z.read(part))
    except etree.XMLSyntaxError:
        return []
    out: list[str] = []
    for tag in ("majorFont", "minorFont"):
        for node in root.iter(f"{A}{tag}"):
            for attr in ("latin", "ea"):
                el = node.find(f"{A}{attr}")
                if el is None:
                    continue
                face = str(el.get("typeface") or "").strip()
                if face:
                    out.append(face)
    return out


def collect_declared_fonts(docx_path: Path) -> Counter[str]:
    """收集「文档实际会用到」的字体声明。

    来源三处，缺一不可：
      1. `document.xml` 里所有 run / 段落标记的显式 `w:rFonts`
      2. `document.xml` 引用到的样式（含 basedOn 链）里的 `w:rFonts`
      3. `styles.xml` 的 `docDefaults` —— 全局默认字体，必然生效

    只取显式名字（ascii / hAnsi / eastAsia / cs），跳过主题字体属性（asciiTheme 等）：
    主题字体是逻辑名，无法直接与 FontNames 比对。
    """
    counter: Counter[str] = Counter()
    try:
        with zipfile.ZipFile(docx_path) as z:
            names = set(z.namelist())
            doc_root = etree.fromstring(z.read("word/document.xml")) if "word/document.xml" in names else None
            styles_root = etree.fromstring(z.read("word/styles.xml")) if "word/styles.xml" in names else None
            theme_faces = _theme_fonts(z, names)
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError) as exc:
        log.warning("读取 docx 字体声明失败：%s（%s）", docx_path.name, exc)
        return counter

    if doc_root is None:
        return counter

    # 1) 正文里的显式声明
    for rfonts in doc_root.iter(f"{W}rFonts"):
        for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
            val = rfonts.get(f"{W}{attr}")
            if val and val.strip():
                counter[val.strip()] += 1

    # 2) 被引用样式（含 basedOn 链）
    if styles_root is not None:
        for name in _style_fonts(styles_root, _style_ids_used(doc_root)):
            counter[name] += 1
        # 3) docDefaults
        for rf in styles_root.iterfind(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}rFonts"):
            for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
                val = rf.get(f"{W}{attr}")
                if val and val.strip():
                    counter[val.strip()] += 1
    # 4) 主题字体：文档只要引用了 *Theme 属性，主题里的实际字型就会生效
    uses_theme = any(
        el.tag == f"{W}rFonts" and any(k.endswith("Theme") or k.endswith("theme") for k in el.attrib)
        for el in doc_root.iter(f"{W}rFonts")
    )
    if uses_theme or (styles_root is not None and any(
        k.endswith("Theme") or k.endswith("theme")
        for rf in styles_root.iter(f"{W}rFonts")
        for k in rf.attrib
    )):
        for face in theme_faces:
            counter[face] += 1
    return counter


def word_font_names(app, cache_key: str | None = None) -> set[str]:
    """Word 可用字体全量集合。late binding 下只能 Count + Item(i)。

    **必须能缓存**：late binding 每个 `Item(i)` 都是一次跨进程调用，本机实测 1532 项
    要 0.5 s。批量 100 份文件逐个重算就是 50 s 的纯浪费，而且字体列表在一次批处理
    期间不会变。缓存键用引擎身份（kind|version|path），换引擎自然失效。
    """
    if cache_key is not None and cache_key in _FONT_CACHE:
        return set(_FONT_CACHE[cache_key])
    coll = app.FontNames
    n = int(coll.Count)
    names: set[str] = set()
    for i in range(1, n + 1):
        try:
            names.add(str(coll.Item(i)))
        except Exception:  # noqa: BLE001
            continue
    if cache_key is not None:
        _FONT_CACHE[cache_key] = frozenset(names)
    return names


def missing_of(declared: Counter[str], available: set[str]) -> list[str]:
    """返回 FontNames 中完全不存在的声明字体，按出现次数降序。

    **必须双向映射**，只做单向会误报。实测（2026-12-09，M2）：
    pdf2docx 重建出的 docx 用 **PostScript 名** 声明字体（`SimSun`），
    而 Word 的 `FontNames` 里是声明名（`宋体`）。只按名字比对，
    会把每个回转文档都报成「缺宋体」，逼使用者去装一个本来就有的字体。

    判据：声明名本身在册 **或** 其任一 PostScript 名在册。
    忽略以 @ 开头的竖排变体（Word 会同时登记 `@宋体` 与 `宋体`）。
    """
    available_norm = {_norm(n) for n in available}
    available_ps: set[str] = set()
    for n in available:
        available_ps |= to_ps_names(n)

    missing: list[tuple[str, int]] = []
    for name, count in declared.items():
        if _norm(name) in available_norm:
            continue
        if to_ps_names(name) & available_ps:
            continue
        missing.append((name, count))
    missing.sort(key=lambda x: (-x[1], x[0]))
    return [n for n, _ in missing]
