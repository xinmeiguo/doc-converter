# case_004 — 告知书 PDF→DOCX（重建型）

## 样本
- `src.pdf`：`notice-form.pdf`（WPS 导出，单页 612×792pt）。
- `out.docx`：本工具 `to-docx` 产物（pdf2docx 0.5.13，`connected_border_tolerance=1.0`）。

## 为什么选它
- 真实客户表单，线框表 + 合并单元格，是 PDF→DOCX 最常遇到的输入形态。

## 基准（2026-12-09 实测）
| 项 | 值 |
|---|---|
| 页数（源 PDF） | 1 |
| PDF 文本字符 | 415 |
| `lost_chars` | **0** |
| `text_ratio`（序列，仅参考） | 0.9855（单元格文字换序所致） |
| 表格 | 1 张 13×6 → 1 张 13×6，`table_shape_gate = true` |
| `images_src/dst` | 0 / 0 |

## 为什么 text_ratio 只有 0.9855 仍算合格
重建会改变单元格内文字的**排列顺序**（同一行里「阅读理解 / PPT 介绍 / 视频」被重排），
序列相似度因此下降，但字符多重集差为 0。`design.md` §7.2 明确：合格判定看 `lost_chars == 0`，
`text_ratio` 只作趋势参考。
