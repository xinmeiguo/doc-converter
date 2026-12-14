"""T0.3 + T0.8 探针：late binding 下 ExportAsFixedFormat 全参数导出。

验证项：
1. 14 个常用命名参数在 late binding（IDispatch 动态解析）下是否被接受
2. 域更新后导出的 PDF 页数，是否与 Word 自己计算的页数一致
3. 书签 / 结构标签 / 文本可提取性是否正常
"""

from __future__ import annotations

import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "src"))

import fitz  # PyMuPDF

from docconv.engines.com_word import (
    WD_EXPORT_ALL_DOCUMENT,
    WD_EXPORT_CREATE_HEADING_BOOKMARKS,
    WD_EXPORT_DOCUMENT_CONTENT,
    WD_EXPORT_FORMAT_PDF,
    WD_EXPORT_OPTIMIZE_FOR_PRINT,
    WD_STATISTIC_PAGES,
    word_app,
)

SRC = ROOT / "samples" / "sample_basic.docx"
OUT = ROOT / "samples" / "sample_basic.pdf"


def main() -> int:
    if not SRC.exists():
        print(f"缺少样本：{SRC}")
        return 1

    OUT.parent.mkdir(parents=True, exist_ok=True)
    if OUT.exists():
        OUT.unlink()

    t0 = time.perf_counter()
    with word_app() as (app, info):
        print(f"引擎: {info.kind} v{info.version} build={info.build}")

        doc = app.Documents.Open(
            FileName=str(SRC),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
        )
        try:
            # 域与目录必须先更新，否则 PDF 里是旧页码
            doc.Fields.Update()
            tocs = doc.TablesOfContents
            n_toc = int(tocs.Count)
            for i in range(1, n_toc + 1):
                tocs.Item(i).Update()
            print(f"目录域数量: {n_toc}")

            doc.Repaginate()
            pages_word = int(doc.ComputeStatistics(WD_STATISTIC_PAGES))
            print(f"Word 计算页数: {pages_word}")

            doc.ExportAsFixedFormat(
                OutputFileName=str(OUT),
                ExportFormat=WD_EXPORT_FORMAT_PDF,
                OpenAfterExport=False,
                OptimizeFor=WD_EXPORT_OPTIMIZE_FOR_PRINT,
                Range=WD_EXPORT_ALL_DOCUMENT,
                From=0,
                To=0,
                Item=WD_EXPORT_DOCUMENT_CONTENT,
                IncludeDocProps=True,
                KeepIRM=True,
                CreateBookmarks=WD_EXPORT_CREATE_HEADING_BOOKMARKS,
                DocStructureTags=True,
                BitmapMissingFonts=True,
                UseISO19005_1=False,
            )
            print("ExportAsFixedFormat: OK（14 个命名参数全部接受）")
        finally:
            doc.Close(SaveChanges=False)

    dt = time.perf_counter() - t0
    if not OUT.exists():
        print("导出失败：文件未生成（这是 design.md §9 提到的静默失败形态）")
        return 2

    d = fitz.open(OUT)
    text = "\n".join(p.get_text() for p in d)
    toc = d.get_toc()
    n_pages = d.page_count
    d.close()

    print("-" * 60)
    print(f"PDF 页数     : {n_pages}  (Word: {pages_word}, 一致: {n_pages == pages_word})")
    print(f"PDF 体积     : {OUT.stat().st_size} bytes")
    print(f"书签数量     : {len(toc)}")
    print(f"耗时         : {dt:.2f} s")
    print(f"文本长度     : {len(text)} chars")
    print(f"首页前 120 字: {text[:120]!r}")
    print(f"含表格关键词 : {'清洗温度' in text}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
