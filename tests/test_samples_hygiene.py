"""样本目录的卫生检查：**这里只放合成样本，且来历必须可查**。

2026-12-16 的教训：`samples/pdf_cases/加密_仅权限限制.pdf` 曾是一份真实客户表单的副本
（公司全称、联系人、电话、地址、身份证号、许可证号），随公开仓库分发了两多月。
事后清空了该目录、把异常样本改成脚本合成、并重写了仓库历史。

这个测试把那次事故的判据固化下来，守三件事：

1. `samples/` 下的二进制必须在清单里（新增文件不登记 → 红）；
2. 清单里的每个文件必须在 `samples/README.md` 里写清来历（文档漂移 → 红）；
3. 样本正文不允许出现手机号/身份证/邮箱/公司名/许可证号等真实信息（命中 → 红）。

**宁可误报也不要漏报**：误报时改样本或把这个正则调准；漏报就是又一次泄露。
"""

from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

import fitz
import pytest

from conftest import ROOT, SAMPLES, require_sample

README = SAMPLES / "README.md"
BINARY_SUFFIXES = {".docx", ".docm", ".pdf"}

# 清单：samples/ 下允许存在的二进制。新增文件必须先登记到这里 + samples/README.md。
SAMPLE_FILES = {
    "broken.docx",
    "font_probe.docx",
    "font_probe.pdf",
    "sample_back.docx",
    "sample_basic.docx",
    "sample_basic.pdf",
    "sample_basic_wps.pdf",
    "pdf_cases/加密_仅权限限制.pdf",
    "pdf_cases/加密_需打开密码.pdf",
    "pdf_cases/扫描件_无文字层.pdf",
    "pdf_cases/损坏.pdf",
}

# 真实信息特征。判据取自那次事故里实际出现过的字段类型。
PII_PATTERNS = {
    # 数字边界必须加：`w:sz="3.199999999999818"` 这种浮点属性里会嵌着 11 位数字，
    # 没有边界就会被误判成手机号（实测在本仓库的 pdf2docx 产物里命中过）。
    "手机号": re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)"),
    "身份证号": re.compile(r"\b\d{17}[\dXx]\b"),
    "邮箱": re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
    "许可证号": re.compile(r"\bTS\d{4,}[A-Z0-9-]*"),
    "公司名": re.compile(r"[\u4e00-\u9fa5]{2,20}(?:有限公司|股份有限公司|集团|药厂)"),
    # 门牌号前面常有空格（`…金流路 399 号`），用 `[\d\s]*` 而不是 `\d*\s*`
    "地址": re.compile(
        r"[\u4e00-\u9fa5]{2,10}(?:省|市)[\u4e00-\u9fa5]{1,12}(?:路|街|园区|镇)[\d\s]*号"
    ),
}


def _text_of(path: Path) -> str:
    """取样本正文。读不出来（坏包 / 损坏 PDF / 需密码）按空文本处理。"""
    suffix = path.suffix.lower()
    try:
        if suffix == ".pdf":
            doc = fitz.open(str(path))
            try:
                return "\n".join(page.get_text("text") for page in doc)
            finally:
                doc.close()
        if suffix in {".docx", ".docm"}:
            with zipfile.ZipFile(path) as z:
                return "\n".join(
                    z.read(name).decode("utf-8", "replace")
                    for name in z.namelist()
                    if name.startswith("word/") and name.endswith(".xml")
                )
    except Exception:  # noqa: BLE001  坏样本本来就打不开，不当失败
        return ""
    return ""


def _sample_binaries() -> list[Path]:
    return sorted(
        p for p in SAMPLES.rglob("*") if p.is_file() and p.suffix.lower() in BINARY_SUFFIXES
    )


def test_no_unlisted_sample_files() -> None:
    """新增样本必须登记：多一个文件、少一个文件都会红。"""
    present = {p.relative_to(SAMPLES).as_posix() for p in _sample_binaries()}
    assert present == SAMPLE_FILES, (
        "samples/ 的文件与清单不一致：\n"
        f"  未登记：{sorted(present - SAMPLE_FILES)}\n"
        f"  清单里有但磁盘上没有：{sorted(SAMPLE_FILES - present)}\n"
        "新增样本请同时更新 samples/README.md 与 SAMPLE_FILES"
    )


def test_every_sample_is_documented() -> None:
    text = require_sample(README).read_text(encoding="utf-8")
    missing = [name for name in sorted(SAMPLE_FILES) if name not in text]
    assert not missing, f"samples/README.md 没写这些样本的来历：{missing}"


@pytest.mark.parametrize("path", _sample_binaries(), ids=lambda p: p.name)
def test_sample_contains_no_personal_data(path: Path) -> None:
    """样本正文不允许出现真实联系方式与单位名——这就是那次泄露的判据。"""
    text = _text_of(path)
    found = {
        label: sorted({m.group(0) for m in pat.finditer(text)})
        for label, pat in PII_PATTERNS.items()
        if pat.search(text)
    }
    assert not found, f"{path.name} 疑似含真实信息：{found}"


def test_golden_synthetic_case_contains_no_personal_data() -> None:
    """唯一入库的黄金样本（case_003，合成）同样要干净。"""
    case = ROOT / "tests" / "golden" / "case_003_toc_merged"
    for name in ("src.docx", "out.pdf"):
        text = _text_of(require_sample(case / name))
        for label, pat in PII_PATTERNS.items():
            match = pat.search(text)
            assert not match, f"case_003/{name} 命中「{label}」：{match.group(0) if match else ''}"


@pytest.mark.parametrize(
    ("label", "text"),
    [
        ("手机号", "联系电话 13900000001"),  # 假号，仅用于验证规则有效
        ("身份证号", "身份证 110101199001011234"),
        ("邮箱", "someone@example.com"),
        ("许可证号", "许可证编号 TS0000TEST-2026"),
        ("公司名", "某某制药设备制造有限公司"),
        ("地址", "某省某市某某路 399 号"),
    ],
)
def test_patterns_catch_leak_shapes(label: str, text: str) -> None:
    """规则自检：每一种真实信息形态都必须被抓到。

    没有这条，将来一个「正则调宽点免得误报」的改动就能让整个守卫失效而没人察觉。
    这里用假号码/假公司名，不写任何真实信息。
    """
    assert PII_PATTERNS[label].search(text), f"「{label}」规则没抓到这类形态：{text}"


def test_patterns_do_not_flag_numeric_attributes() -> None:
    """docx 的浮点属性里会嵌 11 位数字，不能误判成手机号（实测踩过）。"""
    noise = '<w:top w:sz="3.199999999999818" w:val="single"/>'
    for label, pat in PII_PATTERNS.items():
        assert not pat.search(noise), f"「{label}」误报了浮点属性：{noise}"


def test_pdf_cases_are_reproducible(tmp_path: Path) -> None:
    """四类异常样本必须能由脚本重新生成，且判定行为与文件名一致。"""
    sys.path.insert(0, str(SAMPLES))
    try:
        from make_sample import build_pdf_cases
    finally:
        sys.path.pop(0)

    from docconv.engines.pdf2docx import probe

    build_pdf_cases(tmp_path)

    restricted = probe(tmp_path / "加密_仅权限限制.pdf")
    assert restricted.restricted and not restricted.needs_password, "仅权限限制：能开，但禁打印/复制"
    assert probe(tmp_path / "加密_需打开密码.pdf").needs_password
    assert probe(tmp_path / "扫描件_无文字层.pdf").is_scanned

    with pytest.raises(fitz.FileDataError):  # 损坏样本就是要打不开
        probe(tmp_path / "损坏.pdf")
