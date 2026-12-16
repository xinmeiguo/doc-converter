"""字体预检：声明名 ↔ PostScript 名的双向映射，以及「真缺失」的判据。

这里判错的代价是双向的：误报会逼用户去装一个本来就在的字体，
漏报则会静默换字体、改字宽、连分页一起改掉（design.md ADR-010 / §9.4）。
"""

from __future__ import annotations

from collections import Counter

from conftest import SAMPLES, require_sample
from docconv.util import fonts


# ---------------------------------------------------------------- 名映射
def test_declared_name_matches_postscript_name() -> None:
    """pdf2docx 回写的 docx 用 PostScript 名（SimSun），Word 的 FontNames 是「宋体」。"""
    assert fonts.missing_of(Counter({"SimSun": 3}), {"宋体"}) == []
    assert fonts.missing_of(Counter({"宋体": 1}), {"SimSun"}) == []


def test_latin_names_are_matched_case_and_space_insensitively() -> None:
    assert fonts.missing_of(Counter({"Times New Roman": 2}), {"times new roman"}) == []
    assert fonts.missing_of(Counter({"Arial": 1}), {"ArialMT"}) == []


def test_vertical_variant_is_ignored() -> None:
    """Word 会同时登记 `@宋体`（竖排）与 `宋体`，前者不该被当成另一个字体。"""
    assert fonts.missing_of(Counter({"@宋体": 1}), {"宋体"}) == []


def test_truly_missing_font_is_reported_by_frequency() -> None:
    declared = Counter({"方正小标宋简体": 5, "思源宋体": 3, "宋体": 1})
    assert fonts.missing_of(declared, {"宋体"}) == ["方正小标宋简体", "思源宋体"]


def test_to_ps_names_falls_back_to_normalized_name() -> None:
    assert fonts.to_ps_names("宋体") == {"simsun"}
    assert fonts.to_ps_names("Some Vendor Font") == {"somevendorfont"}


# ---------------------------------------------------------------- docx 侧收集
def test_collect_declared_fonts_from_real_docx() -> None:
    src = require_sample(SAMPLES / "font_probe.docx")
    declared = fonts.collect_declared_fonts(src)

    assert declared, "这份样本是专门用来探字体的，必须能收集到声明"
    assert declared["Times New Roman"] > 0
    assert any("宋" in name or "黑" in name for name in declared), "应包含中文字体声明"


def test_broken_docx_does_not_raise() -> None:
    """坏包/非 zip：字体预检是「尽力而为」，读不出来就返回空，不能中断转换。"""
    assert fonts.collect_declared_fonts(SAMPLES / "broken.docx") == Counter()


def test_theme_fonts_are_collected_when_referenced() -> None:
    """模板化文档常见「不写 rFonts、只引用主题」；不认主题字体，预检就是空转。"""
    src = require_sample(SAMPLES / "font_probe.docx")
    declared = fonts.collect_declared_fonts(src)
    # 主题字体（Calibri/Cambria 等）出现在声明里即说明主题分支生效
    assert any(name.lower() in {"calibri", "cambria", "segoe ui"} for name in declared)
