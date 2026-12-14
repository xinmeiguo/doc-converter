"""T0.6 探针：pdf2docx 的表格还原能力（反向闭环）。

链路：sample_basic.docx → sample_basic.pdf（Word 导出）→ pdf2docx → sample_back.docx
然后对比三个层面的结构：
1. 表格个数
2. 每张表的 (行数, 列数)
3. 文本内容是否保留

基准是源 docx，不是中间 PDF —— 因为源 docx 才是「原始结构」。
"""

from __future__ import annotations

import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "src"))

from docx import Document
from pdf2docx import Converter

SRC_DOCX = ROOT / "samples" / "sample_basic.docx"
SRC_PDF = ROOT / "samples" / "sample_basic.pdf"
OUT_DOCX = ROOT / "samples" / "sample_back.docx"


def table_shape(doc: Document) -> list[tuple[int, int]]:
    return [(len(t.rows), len(t.columns)) for t in doc.tables]


def main() -> int:
    if not SRC_PDF.exists():
        print(f"缺少 PDF：{SRC_PDF}")
        return 1
    if OUT_DOCX.exists():
        OUT_DOCX.unlink()

    t0 = time.perf_counter()
    cv = Converter(str(SRC_PDF))
    try:
        cv.convert(str(OUT_DOCX), start=0, end=None, multi_processing=False)
    finally:
        cv.close()
    dt = time.perf_counter() - t0

    if not OUT_DOCX.exists():
        print("pdf2docx 未产出文件")
        return 2

    src = Document(SRC_DOCX)
    back = Document(OUT_DOCX)

    src_tables = table_shape(src)
    back_tables = table_shape(back)
    src_text = "\n".join(p.text for p in src.paragraphs)
    back_text = "\n".join(p.text for p in back.paragraphs)

    print("=" * 64)
    print(f"耗时            : {dt:.2f} s")
    print(f"源 docx 表格    : {src_tables}")
    print(f"回转 docx 表格  : {back_tables}")
    print(f"表格个数        : 源 {len(src_tables)} / 回转 {len(back_tables)}")
    print(f"段落数          : 源 {len(src.paragraphs)} / 回转 {len(back.paragraphs)}")

    # 单元格内容抽查：源表第 2 行第 2 列应含「清洗温度」
    if back.tables and len(back.tables[0].rows) > 1:
        cell = back.tables[0].rows[1].cells[1].text
        print(f"回转表[1][1]    : {cell!r}")
        print(f"关键词命中      : {'清洗温度' in cell}")

    if back.tables and len(back.tables[0].rows) > 4:
        last = back.tables[0].rows[4]
        print(f"末行单元格数    : {len(last.cells)}（源表末行后两列已合并）")

    print(f"源文本长度      : {len(src_text)}")
    print(f"回转文本长度    : {len(back_text)}")
    print("=" * 64)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
