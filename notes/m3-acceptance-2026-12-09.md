# M3 质检指标层验收记录（2026-12-09）

> 口径来源：`design.md` §7。本文件只记实测值，不重述设计。

## 结论

| 任务 | 结论 | 证据 |
|---|---|---|
| T3.1 文本规范化 + 相似度 | 通过 | `tests/test_text_layer.py` 7 项：空白不影响、全半角**会**影响、两次计算相同、`lost_chars` 忽略顺序 |
| T3.2 页眉页脚剥离 | 通过 | 3 页样本：剥离前 `text_ratio` **0.7895** → 剥离后 **1.0000**（`pytest -s` 可见）；页眉 1 行 + 3 个不同页码页脚全部剥掉，只出现一次的顶部标题保留 |
| T3.3 DOCX→PDF 指标 | 通过 | 3 份文件全部产出 §7.1 字段：页数 1/1、2/2、22/22；`text_ratio` 1.0000 / 1.0000 / 0.9964；`lost_chars` 全 0 |
| T3.4 PDF→DOCX 指标 | 通过 | 3 份表单全部产出 §7.2 字段：`lost_chars` 全 0、表格 1/1、形状 1.0；无框表告警路径有单测 |
| T3.5 黄金样本集 | 通过 | `tests/golden/` 5 例（3 DOCX + 2 PDF），每例 `src` + `out` + `expected.json` + `notes.md` |
| T3.6 回归脚本 | 通过 | `pytest tests/` **29 passed**，末尾打印偏差表；坏例实验见下 |
| T3.7 报告输出 | 通过 | 每次运行产出 `_report.json`（schema 1 + summary + results）与 `_report.csv`（UTF-8-SIG，一行一文件，指标列并集） |

## M3 出口实验（删一列 → 回归必须红）

复制 `tests/golden/` 到临时目录，把 `case_001` 的 `src.docx` 表格最后一列外科式删除
（`w:tblGrid` 少一个 `w:gridCol`，每个 `w:tr` 少一个 `w:tc`），用 `DOCCONV_GOLDEN` 指向该副本运行
`pytest tests/test_golden.py`：

```
PYTEST_EXIT=1
用例                   指标              期望       实际
case_001_notice_form   src_tables        [(13, 6)]  [(13, 5)]
case_001_notice_form   src_text_chars    415        326
case_001_notice_form   text_ratio        >=0.995    0.8799
case_001_notice_form   table_shape_gate  True       False
1 failed, 5 passed
```

**结论：指标确实能抓住退化，不是「永远绿」的摆设。** 该实验已固化为
`tests/test_degradation.py::test_deleted_column_is_detected`，日常跑也覆盖。

## 本轮修掉的三个真实缺陷（全部是"指标算错"，不是"转换错"）

### 1. 合并单元格去重不能用 `id(cell._tc)` —— 源文本少算 27%

lxml 的元素代理是临时对象：前一个代理被回收后，后一个元素可能拿到同一个 `id()`，
`seen` 集合于是把**不同单元格**当成重复。实测 `sample_basic.docx` 的 5×4 表只取到表头一行，
源文本 1491 → 1092，`text_ratio` 假跌到 **0.63**（真值 1.00）。
改为把元素本身放进集合（保持引用，identity 稳定）。

### 2. `cell.text` 不含嵌套表格 —— `lost_chars` 虚报 330

`python-docx` 的 `cell.text` 只拼本单元格的 `paragraphs`。FAT 附录重建 docx 顶层 `w:tbl` 22 个，
XML 里共 **99** 个（pdf2docx 把表单嵌成表中表），整块「培训地点 / 培训方式 / 姓名 / Company & Dept.」
被算成丢失。改为递归 `cell.paragraphs + cell.tables` 后 `lost_chars = 0`。
→ **M2 阶段"零丢失"的结论按新口径仍然成立，但当时的方法没有覆盖嵌套表，是运气好。**

### 3. 页脚页码逐页不同 → 页脚永不被剥

原判据「跨页出现 ≥60% 才剥」基于**原文相等**。`第1页共22页` 与 `第2页共22页` 不相等，
22 页文档的页脚全部漏剥，PDF 侧多出 440 字符，`text_ratio` 被拉到 0.83。
改为**先把数字抹成 `#` 再判重复**，但只对本页位于顶部/底部 15% 区域的行生效。
FAT 附录：`text_ratio` 0.8364 → **0.9964**，`lost_chars` 仍为 0。

## 口径细化（与 §7 原文的差异，均为实测驱动）

1. `table_shape_ratio` 在**表格个数不等**时置 `null`，另出 `table_shape_gate`：
   - 22 页 FAT 的 PDF 侧 pdfplumber 检出 59 张（源 22 张），按位置比形状必然 0，
     报 0 等于把「检测碎片化」伪装成「内容错误」。
   - 新增 `table_count_differs` 警告说明原因；形状门禁只在两侧个数相等时生效。
2. TOC 剔除只认「点线引导符 + 页码」形态，不剔「目录」二字：
   源 docx 里「目录」是普通段落，剔了会凭空制造 2 字符丢失（实测）。
3. `text_ratio_low` 只对 DOCX→PDF 计数：重建型天然 0.98 左右（顺序变化），
   拿它当门槛会得出「全部不合格」的假结论。

## COM 收尾方式变更（影响 M1 已验收行为）

`winword.exe` 在最后一个文档关闭后会自行退出；此后 `Quit()` / 代理 `Release` /
`CoUninitialize()` 任一都会向死服务端发 RPC，抛 **0x800706be**（SEH 异常，`try/except` 接不住）。
pytest 默认开 `faulthandler`，表现为「Windows fatal exception」+ 线程栈刷屏，三种写法逐一复现。

现改为：**不调用 Quit/CoUninitialize，代理交给 `_LEAKED` 持有到进程退出，Word 由 PID 差集清理结束。**
实测连续 15 轮会话：`winword.exe` 残留 **0**，`fatal` 输出 **0**。
文档全程 `ReadOnly` 打开，强杀不丢内容；用户自己开的 Word/WPS 不在差集内，不会被误杀。
`design.md` §3.1 已同步修订。

## 实测数据（本机，2026-12-09 22:5x）

| 场景 | 3 份总耗时 | 页数 | text_ratio | lost_chars |
|---|---|---|---|---|
| DOCX→PDF（表单/目录合成/22 页 FAT） | 19.3 s（含指标） | 1/1、2/2、22/22 | 1.0000 / 1.0000 / 0.9964 | 0 / 0 / 0 |
| PDF→DOCX（3 份告知书） | 3.6 s | 1（源 PDF） | 0.9855–0.9856 | 0 / 0 / 0 |

指标开销：单页表单约 0.3 s，22 页 FAT 约 2.6 s（pdfplumber 抽表为主）。
`--no-qc` 可整体跳过。

## 仍未覆盖

- **无框三线表**：pdfplumber 检测不到，走 `table_detect_unreliable` 警告；手头无真实件。
- **`table_shape_ratio` 在个数不等时无数值**：这是有意为之，不是缺陷。
