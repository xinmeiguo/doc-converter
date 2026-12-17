# case_005 — FAT 附录 22 页 PDF→DOCX（重建型，最难的一例）

## 样本
- `src.pdf`：`FAT 附录样本` 的 Word 导出 PDF，22 页 / A4 / 22 个逻辑表。
- `out.docx`：本工具 `to-docx` 产物（pdf2docx 0.5.13，border tolerance 1.0）。

## 为什么选它
- 多页 + 大表 + 嵌套表 + 复选框 + 图片，PDF→DOCX 的全部难点都在这一份里。
- 用来固化「个数比不作门槛、只认字符零丢失 + 大表结构」这条判据。

## 基准（2026-12-09 实测）
| 项 | 值 |
|---|---|
| 页数（源 PDF） | 22 |
| PDF 文本字符 | 11666 |
| `lost_chars` | **0** |
| `text_ratio`（序列，仅参考） | 0.7949（PyMuPDF 文本；重建后文字顺序大范围变化。旧 pdfplumber 口径为 0.8603） |
| 表格 | 源 48 张（PyMuPDF find_tables）→ dst 77 张，`table_count_ratio` 0.6234 |
| 大表（≥5 行） | 源 21 → dst 20 |
| 图片 | 22 / 22 |
| `table_shape_gate` | `null`（个数不等） |

## 关键发现：嵌套表会让“丢失字符”假报 330
pdf2docx 在复杂表单里会**嵌套表格**：本 docx 顶层 `w:tbl` 22 个，XML 里 `w:tbl` 共 **99** 个。
`python-docx` 的 `cell.text` 只拼本单元格的段落，**不含内嵌表格**。
第一版实现只读 `cell.text`，于是整块「培训地点 / 培训方式 / 姓名 / Company & Dept.」被判丢失，
`lost_chars` 虚报 330。改为递归 `cell.paragraphs + cell.tables` 后归零。

这个问题 M2 阶段没暴露，因为当时核对的是「源 docx 的 22 张表 vs 回转 docx 的表」，没有走全文比对。

## 不要用这一例判表格形状
48 vs 77 是按位置对齐必然错位的计数差异（复选框框线、带框段落被识别成表），
`tables_dst` / `big_tables_dst` 并列呈现即可，不设形状门槛。
