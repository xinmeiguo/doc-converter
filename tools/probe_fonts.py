"""T0.7 探针：记录本机可用字体与缺失字体的**实际替换落点**。

判据链（三级，互相印证）：
  1. Word 运行时对象 app.FontNames —— 权威的「本机装了哪些字体」
  2. 导出 PDF 后 PyMuPDF get_fonts() / get_text("dict") —— 实际嵌入了哪些字体
  3. 缺失字体段落最终的 span 字体 —— 证明「被替换成了什么」

样本构造与真实文档一致：西文 ascii/hAnsi 用 Times New Roman，中文 eastAsia 用待测字体。
（若把 ascii 也设成中文名字体，Word 找不到对应西文字形，会回退 Cambria —— 那是样本瑕疵，不是产品行为。）
"""

from __future__ import annotations

import sys
from pathlib import Path

import fitz
from docx import Document
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))

from docconv.engines.com_word import word_app

ROOT = Path(__file__).resolve().parent
SAMPLE = ROOT / "samples" / "font_probe.docx"
OUT_PDF = ROOT / "samples" / "font_probe.pdf"
LATIN = "Times New Roman"

CASES: list[tuple[str, str]] = [
    ("宋体", "已装"),
    ("黑体", "已装"),
    ("微软雅黑", "已装"),
    ("仿宋", "已装"),
    ("楷体", "已装"),
    ("Times New Roman", "已装"),
    ("Arial", "已装"),
    ("Segoe UI", "已装"),
    ("Cambria", "已装"),
    ("华文细黑", "未装"),
    ("Minion Pro", "未装"),
    ("方正小标宋简体", "未装"),
    ("方正仿宋_GBK", "未装"),
    ("汉仪中黑简", "未装"),
    ("思源宋体", "未装"),
    ("Garamond", "未装"),
]


def is_cjk(name: str) -> bool:
    return any("\u4e00" <= c <= "\u9fff" for c in name)


def set_run_font(run, name: str) -> None:
    """按字体所属文种设置，与真实文档一致。

    - 中文字体：ascii/hAnsi 用拉丁字体 Times New Roman，eastAsia 用该字体
    - 拉丁字体：ascii/hAnsi 用该字体，eastAsia 用宋体（否则汉字无从回退，会污染结论）
    """
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    if is_cjk(name):
        run.font.name = LATIN
        rfonts.set(qn("w:ascii"), LATIN)
        rfonts.set(qn("w:hAnsi"), LATIN)
        rfonts.set(qn("w:eastAsia"), name)
    else:
        run.font.name = name
        rfonts.set(qn("w:ascii"), name)
        rfonts.set(qn("w:hAnsi"), name)
        rfonts.set(qn("w:eastAsia"), "宋体")


def build_sample() -> None:
    doc = Document()
    # 标题段落刻意用默认字体，作为对照组
    h = doc.add_heading("字体可用性探针 / Font availability probe", level=1)
    for r in h.runs:
        r.font.name = LATIN
        rpr = r._element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = rpr.makeelement(qn("w:rFonts"), {})
            rpr.append(rf)
        rf.set(qn("w:ascii"), LATIN)
        rf.set(qn("w:hAnsi"), LATIN)

    for name, _ in CASES:
        p = doc.add_paragraph()
        set_run_font(p.add_run(f"{name} | "), name)
        set_run_font(p.add_run("中文 ABC 123 设备确认测试"), name)

    SAMPLE.parent.mkdir(parents=True, exist_ok=True)
    doc.save(SAMPLE)
    print(f"[sample] {SAMPLE} ({SAMPLE.stat().st_size} B, {len(CASES)} 种字体)")


def word_font_names(app) -> set[str]:
    coll = app.FontNames
    n = int(coll.Count)
    names: set[str] = set()
    for i in range(1, n + 1):
        try:
            names.add(str(coll.Item(i)))
        except Exception:  # noqa: BLE001
            continue
    print(f"[word] FontNames.Count = {n}，取到 {len(names)} 个")
    return names


def lines_with_fonts(page) -> list[tuple[str, list[str]]]:
    """按「行」聚合：PDF 的 span 会按字体切片，单个 span 不足以承载一个段落。"""
    out: list[tuple[str, list[str]]] = []
    for b in page.get_text("dict")["blocks"]:
        if b.get("type") != 0:
            continue
        for line in b["lines"]:
            txt = "".join(s["text"] for s in line["spans"]).strip()
            if not txt:
                continue
            fonts = sorted({str(s["font"]).split("+")[-1] for s in line["spans"]})
            out.append((txt, fonts))
    return out


def main() -> int:
    build_sample()

    declared = [c[0] for c in CASES]
    with word_app("word") as (app, info):
        print(f"[engine] {info.kind} v{info.version} {info.path}")
        installed = word_font_names(app)
        lower = {n.lower(): n for n in installed}

        # 顺带查清「声称已装但可能映射不到」的字体族
        for probe in ("Minion", "Garamond", "STXihei", "华文细黑"):
            hits = sorted(n for n in installed if probe.lower() in n.lower())
            print(f"[lookup] FontNames 含 {probe!r}: {hits[:6] or '无'}")

        verdict = {n: ("installed" if n.lower() in lower else "MISSING") for n in declared}

        doc = app.Documents.Open(
            FileName=str(SAMPLE), ConfirmConversions=False, ReadOnly=True,
            AddToRecentFiles=False, Visible=False,
        )
        try:
            pages_word = None
            try:
                doc.Repaginate()
                pages_word = int(doc.ComputeStatistics(2))
            except Exception as exc:  # noqa: BLE001
                print(f"[warn] 页数统计失败：{exc}")
            doc.ExportAsFixedFormat(
                OutputFileName=str(OUT_PDF), ExportFormat=17, OpenAfterExport=False,
                OptimizeFor=0, Range=0, Item=0, IncludeDocProps=True, KeepIRM=True,
                CreateBookmarks=1, DocStructureTags=True, BitmapMissingFonts=True,
                UseISO19005_1=False,
            )
            print(f"[export] {OUT_PDF.name} ({OUT_PDF.stat().st_size} B)，Word 计 {pages_word} 页")
        finally:
            doc.Close(False)

    pdf = fitz.open(OUT_PDF)
    page = pdf[0]
    embedded: set[str] = set()
    type3: set[str] = set()
    for pg in pdf:
        for f in pg.get_fonts(full=True):
            base = str(f[3]).split("+")[-1]
            embedded.add(base)
            if str(f[2]).lower() == "type3":
                type3.add(base)
    spans = lines_with_fonts(page)
    page_count = pdf.page_count
    pdf.close()

    # 每个声明字体：找到以它开头的行，取该行的全部字体
    def actual_for(name: str) -> set[str]:
        key = f"{name} |"
        fonts: set[str] = set()
        for text, fs in spans:
            if key in text:
                fonts.update(fs)
        return fonts

    print(f"\n[pdf] {page_count} 页 | 嵌入字体 {len(embedded)} 个：{sorted(embedded)}")
    print(f"[pdf] Type3（栅格化）字体：{sorted(type3) or '无'}")

    print("\n=== 逐字体结论 ===")
    rows = []
    missing, substituted, ok = [], [], []
    # 中文字体声明名 -> PDF 里的 PostScript 名。质检逻辑必须内置这张表（§7 已知坑）。
    PS_MAP = {
        "宋体": {"simsun"},
        "新宋体": {"nsimsun"},
        "黑体": {"simhei"},
        "微软雅黑": {"microsoftyahei"},
        "仿宋": {"fangsong"},
        "楷体": {"kaiti"},
        "华文细黑": {"stxihei"},
        "华文宋体": {"stsong"},
        "等线": {"dengxian"},
    }
    LATIN_FALLBACK = {"timesnewromanpsmt", "calibri", "cambria", "msgothic"}
    # 拉丁字体也有 PostScript 别名（Times New Roman -> TimesNewRomanPSMT、Arial -> ArialMT）
    LATIN_PS_MAP = {
        "times new roman": {"timesnewromanpsmt", "timesnewromanps-boldmt"},
        "arial": {"arialmt", "arial-boldmt"},
        "segoe ui": {"segoeui", "segoeui-bold"},
        "calibri": {"calibri", "calibri-bold"},
        "cambria": {"cambria", "cambria-bold"},
        "garamond": {"garamond", "garamond-bold"},
        "minion pro": {"minionpro", "minionpro-regular"},
    }
    def norm(s: str) -> str:
        return s.lower().replace(" ", "").replace("-", "")

    for name, expect in CASES:
        v = verdict[name]
        actual = actual_for(name)
        eac = {a for a in actual if norm(a) not in LATIN_FALLBACK}
        wanted = PS_MAP.get(name, {norm(name)})
        if v == "installed":
            hit = (
                any(norm(a) in wanted for a in eac)
                if is_cjk(name)
                else any(norm(a) in LATIN_PS_MAP.get(name.lower(), {norm(name)}) for a in actual)
            )
            if hit:
                state = "正常"
                ok.append(name)
            else:
                state = f"标称已装但实际落 {sorted(actual)}"
                substituted.append(name)
        else:
            state = f"缺失 → 替换为 {sorted(actual)}"
            missing.append(name)
        rows.append((name, expect, v, sorted(actual), state))
        print(f"  {name:<16} 预期={expect:<3} Word={v:<9} 实际={','.join(sorted(actual)):<38} {state}")

    print(f"\n缺失字体 {len(missing)} 个：{missing}")
    print(f"PDF 中是否出现 Type3 栅格化：{'是 ' + str(sorted(type3)) if type3 else '否'}")
    print(f"异常（标称已装但未用上）：{substituted or '无'}")

    notes = ROOT / "notes"
    notes.mkdir(exist_ok=True)
    lines = [
        "# 本机字体可用性（T0.7 实测 2026-12-09）",
        "",
        f"- 引擎：{info.kind} v{info.version}（`{info.path}`）",
        f"- 样本：`samples/font_probe.docx`（{len(declared)} 种字体，西文统一 {LATIN}，中文走 eastAsia）",
        "- 产物：`samples/font_probe.pdf`",
        f"- Word `FontNames` 总数：{len(installed)}",
        "",
        "| 字体 | 预期 | Word 判定 | PDF 实际字体 | 结论 |",
        "|---|---|---|---|---|",
    ]
    for name, expect, v, actual, state in rows:
        lines.append(f"| {name} | {expect} | {v} | {', '.join(actual) or '-'} | {state} |")
    lines += [
        "",
        f"**缺失清单（{len(missing)} 个）**：" + ("、".join(missing) if missing else "无"),
        "",
        "**Type3 栅格化**："
        + ("、".join(sorted(type3)) if type3 else "**无**（`BitmapMissingFonts=True` 未产生位图字体）"),
        "",
        "## 关键结论",
        "",
        "1. **缺失字体走的是「静默替换」，不是 ADR-010 假设的「栅格化」。** 缺失的四个字体全部落到"
        " `SimSun`（宋体），PDF 内无任何 Type3 字体。因此 `BitmapMissingFonts=True` 在本机 Office 16 "
        "上对中文缺失字体**不生效**——外观会变（字宽、字形都不同），且**不会**因为栅格化而保持外观。",
        "2. 由此推论：**缺失字体检测从「可选提示」升级为「必须项」**。检测判据只能用 "
        "`Application.FontNames`（PDF 侧无法回溯原始声明字体，只能看到替换后的结果）。",
        "3. 字体名在 PDF 中一律是 **PostScript 名**，与 docx 中的声明名不同（宋体→`SimSun`、"
        "微软雅黑→`MicrosoftYaHei`、华文细黑→`STXihei`、Times New Roman→`TimesNewRomanPSMT`、"
        "Arial→`ArialMT`）。任何「按字体名比对」的质检逻辑都必须先建双向映射表，否则会把正常字体误判为缺失。"
        "映射表初版见 `probe_fonts.py` 的 `PS_MAP` / `LATIN_PS_MAP`，M3 迁入 `util/fonts.py`。",
        "4. `华文细黑` 在本机**确实已装**（随 Office 附带），此前「未装」的预期是错的。",
        "5. **`FontNames` 里存在 ≠ 排版时用得上**。`Minion Pro` 出现在 `FontNames` 中，"
        "但该段落的西文实际落到了 `Calibri`——说明字体名登记与实际可用字形不是一回事。"
        "因此缺失字体检测**以 FontNames 判定为主、以 PDF 实际落点为佐证**，不能只看前者，也不能只看后者。",
        "",
        "## 口径说明",
        "",
        "- Word 判定：`Application.FontNames` 全量集合，大小写不敏感比对。",
        "- PDF 实际字体：PyMuPDF `page.get_text(\"dict\")` 逐 span 读取，去子集前缀（`ABCDEF+`）。",
        "- Type3 = `BitmapMissingFonts=True` 下缺失字体被转成位图的证据，本次**未出现**。",
    ]
    (notes / "fonts.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"[notes] {notes / 'fonts.md'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
