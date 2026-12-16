# samples/ — 测试样本的来历与规矩

> **硬规矩**：本目录下所有二进制必须同时满足两条。
>
> 1. **不含任何真实信息**——不出现真实单位名、人名、电话、地址、身份证号、许可证号。
> 2. **来历可查**——必须登记在下表，并写清由哪个脚本或哪一步引擎产生。
>
> 新增样本不登记，`tests/test_samples_hygiene.py` 直接失败；样本正文命中真实信息特征，同样失败。

| 文件 | 产生方式 | 用途 |
|---|---|---|
| `sample_basic.docx` | `python samples/make_sample.py` | 合成正文：TOC 域、合并单元格、页眉页脚、中英混排 |
| `sample_basic.pdf` | `tools/probe_pdf2docx.py` 里用 Word `ExportAsFixedFormat` 导出上面那份 | DOCX→PDF 的对抗样本（跨引擎对照） |
| `sample_basic_wps.pdf` | `tools/probe_wps.py` 用 WPS 导出同一份 docx | 另一条渲染路径（WPS）的对照 |
| `sample_back.docx` | `tools/probe_pdf2docx.py`：`sample_basic.pdf` 经 pdf2docx 回转 | PDF→DOCX 的产物对照 |
| `font_probe.docx` | `python tools/probe_fonts.py` | 16 种字体的探针文档 |
| `font_probe.pdf` | 同上（Word 导出） | 字体替换实测的产物 |
| `broken.docx` | 手写字节，不是合法 zip | 只用于「坏包」失败路径 |
| `pdf_cases/加密_仅权限限制.pdf` | `samples/make_sample.py`（`build_pdf_cases`） | 可打开、禁打印/禁复制 |
| `pdf_cases/加密_需打开密码.pdf` | 同上 | `needs_pass=1`，应跳过 |
| `pdf_cases/扫描件_无文字层.pdf` | 同上 | 纯图片页，应跳过 |
| `pdf_cases/损坏.pdf` | 同上 | PDF 头 + 垃圾字节，解析应失败 |

## 为什么定这条规矩

2026-12-16 之前，`pdf_cases/加密_仅权限限制.pdf` 放的是一份**真实客户表单的副本**——
含公司全称、联系人、电话、地址、身份证号、许可证号，并且随公开仓库分发了两个多月。
发现后做了三件事：清空该目录、把四类异常改成脚本合成、重写仓库历史并重建仓库。

结论很明确：**样本目录是泄露风险最高的地方**，因为它是「随手把客户文件拖进来」最自然的落点。
所以：

- 新样本一律先写生成代码，再 `git add` 生成物；
- 引擎产物（Office / WPS / pdf2docx 的输出）也要写清是哪一步产生的；
- 拿不准某份二进制是否安全时，不要提交——先问自己「这段内容如果被公开，会怎样」。