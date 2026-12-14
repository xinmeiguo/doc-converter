"""文本层单测（T3.1）。

验收要求：同一文本对两次计算完全相同；空白差异不影响；**全半角差异会影响**。
最后一条容易被「顺手做个 NFKC」破坏，因此单独用一个断言钉住。
"""

from __future__ import annotations

from docconv.qc import text as qtext


def test_whitespace_ignored() -> None:
    assert qtext.normalize("a b\n\tc\u3000d") == qtext.normalize("abcd")


def test_zero_width_removed() -> None:
    assert qtext.normalize("a\u200bb\ufeffc\u200dd") == "abcd"


def test_fullwidth_is_not_normalized() -> None:
    """不做全半角转换（design.md §7 开头）：Ａ != A，差异必须保留。"""
    assert qtext.normalize("Ａ") != qtext.normalize("A")
    assert qtext.seq_ratio(qtext.normalize("ＡＢＣ"), qtext.normalize("ABC")) < 1.0


def test_seq_ratio_is_deterministic() -> None:
    a = qtext.normalize("清洗温度 Washing temperature 80℃" * 40)
    b = qtext.normalize("温度清洗 Washing temperature 80℃" * 40)
    assert qtext.seq_ratio(a, b) == qtext.seq_ratio(a, b)


def test_lost_chars_ignores_order() -> None:
    """重建型转换会换顺序，字符多重集差必须为 0（§7.2 第 1 条）。"""
    src = qtext.normalize("阅读理解PPT介绍视频现场指导")
    dst = qtext.normalize("视频现场指导阅读理解PPT介绍")
    assert qtext.seq_ratio(src, dst) < 1.0
    assert qtext.lost_chars(src, dst) == 0
    assert qtext.extra_chars(src, dst) == 0


def test_lost_chars_only_counts_missing() -> None:
    assert qtext.lost_chars("abcd", "abce") == 1
    assert qtext.extra_chars("abcd", "abce") == 1
    assert qtext.lost_chars("abcd", "abcdff") == 0


def test_toc_line_detection() -> None:
    assert qtext.looks_like_toc_line("1.第1章Section1....................1")
    assert qtext.looks_like_toc_line("1.1　子章节 Subsection …… 12")
    # 正文里的「目录」标题不是目录条目，剔掉会凭空制造字符丢失
    assert not qtext.looks_like_toc_line("目录")
    assert not qtext.looks_like_toc_line("本章描述设备的设计要求与验证方法。")
