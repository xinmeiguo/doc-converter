"""为 FAT 附录生成「另存为 PDF」基准（SaveAs2 路径，区别于 ExportAsFixedFormat）。

用途：与 docconv 的 ExportAsFixedFormat 产物做独立对照，验证导出参数无副作用。
"""

from __future__ import annotations

import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO / "src"))

import win32com.client.dynamic

WORD_CLSID = "{000209FF-0000-0000-C000-000000000046}"

SRC = REPO / "samples" / "fat-appendix-22p.docx"  # 客户样本，不入库
OUT_DIR = REPO / "out_fat"
WD_FORMAT_PDF = 17


def main() -> int:
    if not SRC.is_file():
        print(f"样本缺失（客户原件不入库）：{SRC}")
        return 2
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    dst = (OUT_DIR / (SRC.stem + "_baseline_saveas.pdf")).resolve()
    if dst.exists():
        dst.unlink()

    app = win32com.client.dynamic.Dispatch(WORD_CLSID)
    print("引擎 Path:", app.Path, "| Version:", app.Version)
    app.Visible = False
    app.DisplayAlerts = 0
    app.AutomationSecurity = 3

    doc = None
    try:
        # 绝对路径：WINWORD 按自己的 cwd 解析相对路径（T1.1 的坑）
        doc = app.Documents.Open(str(SRC.resolve()), ReadOnly=True, AddToRecentFiles=False)
        doc.Fields.Update()          # 更新全部域（含 EQ 公式域）
        for sec in doc.Sections:
            for hf in (sec.Headers, sec.Footers):
                for i in range(1, hf.Count + 1):
                    hf.Item(i).Range.Fields.Update()

        repaginate_pages = doc.ComputeStatistics(2)  # wdStatisticPages
        doc.SaveAs2(str(dst), FileFormat=WD_FORMAT_PDF)
        print(f"Word 统计页数: {repaginate_pages}")
        print(f"已生成基准: {dst}  ({dst.stat().st_size:,} B)")
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=0)
            except Exception as exc:  # noqa: BLE001
                print("Close 异常:", exc)
        try:
            app.Quit()
        except Exception as exc:  # noqa: BLE001
            print("Quit 异常:", exc)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
