"""生成 T0.3 测试样本：含目录域、合并单元格表格、页眉页脚、中英混排。

样本特征刻意覆盖转换中最容易出问题的部分：
- TOC 域（需要 Fields.Update 才会算出正确页码）
- 合并单元格（跨行/跨列）
- 页眉页脚（影响文本比对，后续 QC 需要剥离）
- 中英混排（字体度量与断行）
"""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def add_toc(paragraph) -> None:
    """插入 TOC 域。Word 打开后需更新域才会出现条目。"""
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), r'TOC \o "1-3" \h \z \u')
    run = OxmlElement("w:r")
    txt = OxmlElement("w:t")
    txt.text = "（目录域：转换为 PDF 前应已更新）"
    run.append(txt)
    fld.append(run)
    paragraph._p.append(fld)


def add_field(paragraph, instr: str, placeholder: str = "?") -> None:
    """插入单域（PAGE / NUMPAGES）。占位文本故意写成 ?，未更新时一眼可见，
    不会像写 "1" 那样在页数不对时仍然"看起来正常"。"""
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    run = OxmlElement("w:r")
    txt = OxmlElement("w:t")
    txt.text = placeholder
    run.append(txt)
    fld.append(run)
    paragraph._p.append(fld)


def build(out: Path) -> None:
    doc = Document()

    # 页面与页边距（按 A4 纵向）
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.5)
    sec.top_margin = sec.bottom_margin = Cm(2.54)

    # 页眉页脚
    sec.header.paragraphs[0].text = "APS1500-AMD 器具清洗机 · 设计确认文件"
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run("第 ")
    add_field(fp, "PAGE")
    fp.add_run(" 页 共 ")
    add_field(fp, "NUMPAGES")
    fp.add_run(" 页 · 受控文件")

    # 正文样式
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run("Design Qualification Report")
    r.bold = True
    r.font.size = Pt(18)
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.add_run("设计确认报告 · APS1500-AMD").font.size = Pt(14)

    doc.add_paragraph("目 录")
    add_toc(doc.add_paragraph())

    for i in range(1, 4):
        doc.add_heading(f"{i}. 第 {i} 章 Section {i}", level=1)
        doc.add_paragraph(
            "本章描述设备的设计要求与验证方法。The equipment shall be designed, "
            "fabricated and installed in accordance with GMP requirements. "
            "所有与产品接触的部件材质应为 316L 不锈钢，表面粗糙度 Ra ≤ 0.6 μm。"
            * (3 if i == 1 else 1)
        )
        doc.add_heading(f"{i}.1 子章节 Subsection", level=2)
        doc.add_paragraph("关键参数见下表，表中数据需逐项确认。Key parameters are listed below.")

        rows, cols = 5, 4
        table = doc.add_table(rows=rows, cols=cols)
        table.style = "Table Grid"
        headers = ["序号 No.", "参数 Parameter", "设定值 Setpoint", "允许偏差 Tolerance"]
        for c, h in enumerate(headers):
            cell = table.cell(0, c)
            cell.text = h
            for p in cell.paragraphs:
                for run in p.runs:
                    run.bold = True

        data = [
            ["1", "清洗温度 Washing temperature", "80 ℃", "± 2 ℃"],
            ["2", "清洗时间 Washing time", "15 min", "± 30 s"],
            ["3", "最终淋洗电导率 Final rinse conductivity", "≤ 1.0 μS/cm", "—"],
            ["4", "压缩空气压力 Compressed air pressure", "0.6 MPa", "± 0.05 MPa"],
        ]
        for r_i, row in enumerate(data, start=1):
            for c_i, val in enumerate(row):
                table.cell(r_i, c_i).text = val

        # 合并单元格：让末行后两列合并，验证跨列合并的导出表现
        table.cell(rows - 1, 2).merge(table.cell(rows - 1, 3))

    doc.add_paragraph()
    doc.add_paragraph("文档结束 · End of document")

    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out)
    print(f"已生成: {out}  ({out.stat().st_size} bytes)")


if __name__ == "__main__":
    root = Path(__file__).resolve().parent
    build(root / "sample_basic.docx")
