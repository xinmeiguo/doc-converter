# design.md — 怎么做，以及每个决策为什么不走另一条路

> 本文件只回答「怎么做」「受什么约束」「为什么不选别的」。
> 不重复 `purpose.md` 里的目标与非目标，不写任务排期（`task.md`）。
> **修改本文件时必须新增或修订 ADR，不得静默改变已定决策。**

---

## 0. 环境事实（2026-12-09 本机实测，非推测）

| 项 | 实测结果 | 影响 |
|---|---|---|
| Microsoft Office | 已安装，`C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE`，FileVersion **16.0.20625.20174** | 真 Word 可用，DOCX→PDF 有最优引擎 |
| `Word.Application` ProgID | `HKCU:\Software\Classes\Word.Application` 由 WPS 写入。**同一 ProgID 在不同调用方式下结果不同**：PowerShell `New-Object -ComObject` → WPS（`Path=...\Kingsoft\WPS Office\...\office6`，v12.0）；pywin32 `dynamic.Dispatch` → 真 Word（v16.0）。两者 `Name` 都自称 "Microsoft Word" | **ProgID 不可依赖**，仅作兜底；`Name` 不可作身份判据（ADR-002） |
| 字体 | Word `FontNames` **1532** 个。已装中文：宋体/黑体/微软雅黑/仿宋/楷体/华文细黑；已装西文：Times New Roman/Arial/Segoe UI/Cambria/Garamond。**确实缺失**：方正小标宋简体、方正仿宋_GBK、汉仪中黑简、思源宋体 | 缺失字体被**静默替换为 SimSun**，`BitmapMissingFonts` 不生效（ADR-010 修订）；检测须前置 |
| 字体名体系 | PDF 内为 PostScript 名：`宋体→SimSun`、`微软雅黑→MicrosoftYaHei`、`华文细黑→STXihei`、`Times New Roman→TimesNewRomanPSMT`、`Arial→ArialMT` | 质检比对字体必须走映射表，否则误判 |
| CLSID `{000209FF-0000-0000-C000-000000000046}` | HKLM 的 `LocalServer32` 指向真 WINWORD.EXE；但 **HKCU 与 HKCR 合并视图的 `LocalServer32` 指向 WPS 的 `wps.exe /Automation`**。实测 pywin32 直连该 CLSID **3/3 启动 winword.exe**（新增 PID 22064 / 16984 / 8028，WPS 进程数不变），返回 v16.0.20625 | CLSID 直连稳定拿到真 Word，是主路径。**注册表指向与实际启动不一致，机制未查清 → 必须有运行时校验** |
| WPS | 已安装，v12.1.0.28043。注册了**独立 ProgID `KWps.Application`**（CLSID `{000209FF-0000-4b30-A977-D214852036FF}`，注册在 HKCU）；同时把 `CLSID\{000209FF-0000-0000-C000-...}` 在 HKCU/HKCR 的 `LocalServer32` 覆盖为 `wps.exe /Automation` | 可作**明确指定**的降级引擎。与 Word 导出存在排版差异（同文档实测文本相似度 **0.9846**，体积小 38%） |
| LibreOffice | **未安装** | 不进入探测链；相关 ADR 仍写清「为什么不选」（ADR-003） |
| Python | 3.13.12 / 3.14.3 双版本（`.workbuddy/binaries/python/versions`） | 锁定 **3.13**，见 §8 |
| 已装库 | PyMuPDF 1.27.2、pdfplumber 0.11.9、python-docx 1.2.0、pypdf、pdf2image、lxml | 质检链路无需新增依赖（2026-12-17 起质检只用 PyMuPDF，pdfplumber 已移出依赖） |
| poppler | `pdftotext` / `pdftoppm` / `pdfinfo` 可用（scoop） | 备用命令行兜底 |
| 未装 | `pywin32`、`pdf2docx`、`docling` | 需在 venv 内安装 |

---

## 1. ADR（架构决策记录）

### ADR-001：DOCX→PDF 走 COM 调用本机 Office，不自建渲染

- **决策**：通过 `pywin32` 驱动本机 Word / WPS 导出 PDF。
- **备选与否决理由**：
  - `mammoth` / `pandoc` → HTML → `weasyprint` / `wkhtmltopdf`：**否决**。这条路只搬内容不搬排版，分页、页眉页脚、文本框、浮动图形、目录域、东亚字体度量全部丢失。用户的核心诉求是排版保真，这条路从根上做不到。
  - Aspose.Words / Spire.Doc：**否决**。商业授权，且对复杂中英混排的字体替换策略不如原生 Word。
  - 自研 DOCX 渲染器：**否决**。工作量等于重写一个排版引擎，与本项目目标不匹配。
- **代价**（必须写进文档给使用者看）：本工具不是独立转换器，**依赖本机 Office**；COM 单线程，不能并发。

### ADR-002：引擎必须按 CLSID 探测，禁止裸 `Dispatch("Word.Application")`

- **证据**：本机实测 `New-Object -ComObject Word.Application` 返回的 `Path` 指向 WPS 的 `office6`，`Version 12.0`，但 `Name` 仍是 `Microsoft Word`。说明用户级 ProgID 被 WPS 覆盖，且**自报名称不可作为判据**。
- **决策**：
  1. 按 CLSID 直连，统一用 **late binding**：`win32com.client.Dispatch("{000209FF-0000-0000-C000-000000000046}")`。**不得使用 `gencache.EnsureDispatch`**——它运行时会写 `gen_py` 缓存目录，打包后该路径可能只读或被清理，导致转换静默失败（理由见 ADR-013）。late binding 同样支持 CLSID 解析。
  2. 失败再降级到 WPS 的**独立 ProgID** `KWps.Application`（实测存在，CLSID `{000209FF-0000-4b30-A977-D214852036FF}`）。**不使用 `Word.Application` 做降级目标**——它的指向随调用方式与 WPS 运行状态变化，不可预测（见 §0）。
  3. **每次实例化后必须做身份校验**，判据只用 `Path`：
     - `Path` 含 `Microsoft Office` 且含 `WINWORD` → `engine = "word"`
     - `Path` 含 `Kingsoft` 或 `WPS` → `engine = "wps"`
     - 其他 → `engine = "unknown"`，按失败处理
  4. 实际引擎写入报告的 `engine_used` 字段。**禁止静默替换引擎。**
- **理由**：同一份 docx 在 Word 与 WPS 下导出，分页位置和表格边框粗细存在可见差异。若使用者以为在用 Word、实际是 WPS，保真度问题无法归因。

### ADR-003：PDF→DOCX 不使用 LibreOffice

- **否决理由**：LibreOffice 的 PDF 导入（Draw 层）把整页当作一个绘图画布，所有内容变成绝对定位的图形框。表格会变成一堆互不相连的文本框，**完全不可编辑**——恰恰违背 G2 的核心诉求。
- 附带：本机也未安装 LibreOffice。

### ADR-004：保真度必须量化，且渲染型与重建型用不同标尺

- **决策**：每次转换计算指标并落盘，阈值见 `purpose.md` §6，口径见 §7。
- **关键区分**：

  | | DOCX→PDF（渲染型） | PDF→DOCX（重建型） |
  |---|---|---|
  | 结构信息 | 源与目标同源，可要求严格一致 | 目标结构是**反推**出来的 |
  | 页数 | **必须完全相等** | **不得作为指标** |
  | 主指标 | 文本一致率、表格行列数 | 表格个数、行列数一致率 |

- **为什么 PDF→DOCX 不能考核页数**：DOCX 没有固定页，分页由 Word 按字体和版心流式重排。以页数考核会出现「转换质量很好但被判失败」的荒谬结果。这一条不写清楚，后续维护者一定会加错指标。

### ADR-005：PDF→DOCX 以 pdf2docx 为基线，docling 为可选增强

- **pdf2docx**：基于 PyMuPDF，读取页面 `drawing` 对象（线段、矩形）判定表格边框，再按网格切分文字块重建单元格，支持跨行跨列合并。**对有线框表格效果好**，纯 pip 安装，无模型下载。
- **docling**：IBM 开源，TableFormer 做表格结构识别，对**无框表 / 三线表 / 跨页表**更强，输出 DOCX 时保留表格对象。需 `torch`（约 2GB），CPU 上单文件可能分钟级。
- **决策**：默认 `pdf2docx`；当质检指标低于阈值时，报告给出 `建议以 --engine docling 重跑` 的提示，**但不自动切换**（自动切换会让单文件耗时不可控，且需要额外 2GB 依赖才能跑通默认路径）。

补三条 2026-12-09 实测（`notes/m2-acceptance-2026-12-09.md`）：

1. **`connected_border_tolerance` 必须从默认 0.5 提到 1.0**。默认值下，行与行之间的横线只要断开 0.5pt 就被判成两张表，19 行的大表被切成一片单行碎片。实测 22 页 FAT 附录：表数 92→77、单行碎片 52→40，且 22 个源表全部还原为完整大表；简单表格（13×6 表单、3 张 5×4 表）无任何副作用。阈值 ≥1.0 后结果饱和，取 1.0。
2. **pdf2docx 不写页眉页脚，`_parse_document()` 是空实现（源码里就是 `# TODO`）**。PDF 页面顶部/底部的内容会被当正文塞进节里，这是页数膨胀与「伪页眉」的直接来源，**靠参数解决不了**。只能在后处理阶段压缩 `header_distance` / `footer_distance`（见 §3.3）。
3. **列宽还原会退化**。列结构识别失败时（如源 19×14 被识别成 19×8），pdf2docx 输出**等分列宽**，导致单元格换行增多、行高被撑开、闭环页数上涨。这一项当前无法修，交由 docling 分支兜底。

- 二者通过同一 `DocxRebuildEngine` 接口接入，切换只影响适配器。

### ADR-006：扫描件不做 OCR，检测到即跳过

- 判据：用 PyMuPDF 检查页面是否有可提取文本层——`page.get_text("text").strip()` 长度 / 页面字符覆盖。若**全文有效字符 < 20 且图片面积占比 > 70%**，判定为扫描件 → `status = skipped`，`reason = "no_text_layer"`。
- **权限限制的判定不能用 `is_encrypted`**（实测 2026-12-09）：仅权限密码的 PDF `is_encrypted=False`、`needs_pass=0`、`permissions=-3392`；未加密 PDF 的 `permissions` 是 `-4` 而不是 `-1`。正确判据是逐位查 `PDF_PERM_PRINT` / `PDF_PERM_COPY`。只有 `needs_pass=1` 且 `authenticate("")<=0` 才是"需打开密码 → 跳过"。
- 不引入 OCR：违背 `purpose.md` §5，且 OCR 反推出的表格必然不可信。

### ADR-007：源文件只读，输出到独立目录，永不覆盖

- 打开文档一律 `ReadOnly=True`；输出默认落在 `OUT` 目录（默认 `./out`），保持输入相对目录结构。
- 目标文件已存在时追加 `_1`、`_2`，**不覆盖、不静默删除**。
- 理由：GMP 文件是受控文档，任何隐式覆盖都是不可接受的。

### ADR-008：不用多线程，并行靠多进程（默认串行）

- **约束**：COM 是 STA（单线程套间），一个 Word 实例只能被创建它的线程驱动。多线程共享实例必然崩溃。微软 KB257757 明确声明 Office 不支持多线程 / 无人值守自动化，症状为对话框阻塞、内存泄漏、重入崩溃，以及最恶劣的一种——`ExportAsFixedFormat` **不抛异常但没生成文件**（静默失败），这会直接摧毁保真度的可信度。
- **决策**：
  1. **默认 `--workers 1`**：单进程 + 复用同一个引擎实例，串行处理全部文件。省掉每文件 1.5–3 s 冷启动，是收益最大的一步。
  2. **需要并行时用多进程**（`--workers N`，建议 2–4）：主进程切分任务，`subprocess` 起 N 个 worker，各自持有独立 Word 实例。进程隔离避免 STA 混乱与崩溃传播。
  3. 无论哪种，单文件之间 `try/except` 隔离，失败不中断整批；实例被污染（连续 2 次在 `open` 阶段失败）时重建一次。
- **否决「多线程 + 多实例」**：同样的并行度，风险高一个数量级，收益被 Word 的全局资源争用（`Normal.dotm`、字体缓存、用户配置）吃掉。

### ADR-009：锁定 Python 3.13

- 3.14 太新，`pywin32` 与 `pdf2docx` 的轮子成熟度不确定；3.13 有稳定轮子。
- 项目内建 `.venv`，`python -m venv .venv --python 3.13`，所有脚本通过 venv 解释器运行，不污染系统环境。

### ADR-010（2026-12-09 实测修订）：缺失字体必须**转换前**检测，不能指望 `BitmapMissingFonts`

- **原决策（已证伪）**：导出时传 `BitmapMissingFonts=True`，假设缺失字体按字形位图（Type3）嵌入，外观不走样、仅文字不可搜索。
- **实测反证**（`probe_fonts.py`，16 种字体，结果见 `notes/fonts.md`）：
  1. 4 个本机确实缺失的中文字体（方正小标宋简体、方正仿宋_GBK、汉仪中黑简、思源宋体）**全部被静默替换为 `SimSun`（宋体）**，字形与字宽都变了。
  2. 导出 PDF 内 **Type3 字体数为 0** —— 参数被接受（无 `com_error`）、行为未生效。`BitmapMissingFonts` 在本机 Office 16 + 中文字体场景下不产生栅格化。
  3. 反例：`Minion Pro` 出现在 `Application.FontNames`（1532 个）中，但该段落的西文实际落到 `Calibri`。**「名字登记在册」不等于「排版时用得上」**。
- **修订后的决策**：
  1. **导出前预检**：打开文档后，用 `app.FontNames` 全量集合（大小写不敏感）比对文档中实际声明用到的字体名，缺失项写入 `JobResult.warnings`（`missing_font: <name>`），并在控制台醒目输出。
  2. **仍保留 `BitmapMissingFonts=True`**：无害，且在部分西文字体场景下可能生效；**但不得据此声称"外观不走样"**，质量保证只认预检结果。
  3. **`FontNames` 存在但实际未用上**（Minion Pro 型）记为 `font_substituted` 警告，判据由质检阶段用 PDF 侧 span 字体佐证，不在转换阶段武断判定。
  4. 报告中的字体清单是**告知性**的，不阻断转换；是否重跑由使用者决定（源文档字体应装在执行转换的机器上）。
- **连带约束（质检必须遵守）**：字体在 PDF 中一律以 **PostScript 名**出现，与 docx 声明名不同名。必须内置双向映射表（`PS_MAP` / `LATIN_PS_MAP`，初版见 `probe_fonts.py`，M3 迁入 `util/fonts.py`），否则会把 `宋体→SimSun`、`Arial→ArialMT` 误判为字体丢失。

### ADR-011：虚拟打印机（Microsoft Print to PDF）只作降级兜底，不作主路径

- **已评估（2026-12-09）**：`app.ActivePrinter = "Microsoft Print to PDF"` + `doc.PrintOut(PrintToFile=True)` 技术上可行，且不依赖 Word 的 PDF 导出组件。
- **否决作为主路径的三条理由**：
  1. **输出文件名不可控**：`PrintToFile=True` 时 Word 会弹「输出到文件」对话框，`DisplayAlerts=0` **抑制不住**。无人值守必须预改驱动配置或注册表把输出路径固定，等于每个文件改一次配置，批量能力当场消失。
  2. **打印管线是页级语义，不是文档级语义**：PDF 大纲/书签**必定丢失**（打印没有目录这个概念），内部超链接大概率丢失，无法产出 Tagged PDF（连带影响后续 PDF→DOCX 的抽取质量）。企业常见的第三方虚拟打印机（PDFCreator、Foxit）带 0.1–0.16 英寸硬边距，Word 会为此**缩小版心** → 分页与屏幕显示不一致，正面撞上唯一的验收目标。
  3. **引入 spooler 全局串行**：Print Spooler 是单一系统服务，所有任务排队进同一队列。用它做批量不但不提升并发，反而新增一个全局瓶颈；多任务同时打印还会互抢输出文件名。
- **附带成本**：GDI → XPS → PDF 两跳转换，比直接生成慢 2–5 倍。
- **保留用途**：仅当 `ExportAsFixedFormat` 在异常 Office 版本上抛错时，退到打印路径产出一份降级 PDF，并在报告 `warnings` 记 `degraded_virtual_printer`。

### ADR-012：PDF→DOCX 不引入商业库，维持开源方案

- **已评估**：Aspose.PDF for .NET 的 DOC Converter 能力确实更强（表格/网格重建为原生 Word 表格、支持跨行跨列与嵌套、原生并行、无需 Office），挂牌价约 8,028，Aspose.Total 约 26,777（ComponentSource，货币以站点为准）。
- **决策：不采购**。本项目为个人自用、文件量有限，授权成本与收益不匹配；`pdf2docx` 对线框表格已能覆盖主要场景。
- **代价（必须承认）**：无框三线表、复杂嵌套表的还原率低于商业库。该差距由 §7.2 的容差阈值（表格个数 90% / 行列形状 85%）显式承认，不用"视觉效果还可以"这种话掩盖。
- **升级路径**：若黄金样本回归连续两个里程碑低于阈值，再重新评估商业库，并修订本条 ADR。

### ADR-013：交付形态用「绿色目录版」，否决 PyInstaller onefile

- **前提澄清**：目标机器**仍必须有 Office 或 WPS**，因为 `ExportAsFixedFormat` 调的是本机 Word。打包的目标不是「免依赖」，而是「免装 Python、解压即用、启动快」。`PDF→DOCX` 不依赖 Office，可独立工作。
- **决策**：交付为目录形式，内部固定解释器，不使用系统 PATH。

  ```
  docconv/
  ├── runtime/          # python-3.13-embed-amd64 官方 embeddable
  ├── lib/              # pip install --target 装在此处
  ├── src/docconv/
  ├── config.toml
  └── docconv.bat       # 调用 runtime\python.exe -m docconv.cli
  ```

- **否决 PyInstaller `--onefile`**：
  1. **启动 2–5 s**（每次自解压 100+ MB 到临时目录），与「快速使用」这个需求直接冲突。
  2. **自解压 exe 是 Defender 误报高发形态**。xin 在 WinForms 460-DLL 项目上已遭遇过扫描风暴，同类成本不值得再付一次。
  3. 单文件带来的分发便利，用 Inno Setup 打安装包即可获得，且无副作用。
- **否决 Nuitka**：编译链复杂，`pywin32` / `opencv` 需手工 `--include-package`，编译首次 10–30 分钟；个人项目下收益不抵维护成本。若将来需要更小体积与更快启动再评估。
- **可选升级**：需要「只发一个文件」时，用 Inno Setup 把绿色目录打成 `setup.exe`，启动速度与目录版一致。
- **打包形态的两条硬约束**：
  1. **统一用 late binding**：`win32com.client.Dispatch("{000209FF-0000-0000-C000-000000000046}")`。不得用 `gencache.EnsureDispatch`——它运行时会写 `gen_py` 缓存目录，打包后该路径可能只读或被清理，导致转换静默失败。ADR-002 已按本条统一。
  2. **`ExportAsFixedFormat` 的命名参数在 late binding 下已实测通过**（2026-12-09）：除 `FixedFormatExtClassPtr` 外的 14 个命名参数全部被接受，无 `com_error`，**无需**位置参数或 VBScript 桥接。

### ADR-014：GUI 用 PySide6 + 系统原生 Mica，不拆前后端（材质部分已被 ADR-016 取消）

- **视觉目标**：轻量，且尽可能接近 macOS glass 观感。
- **环境支撑**：Windows 11 Build 26300，支持 `DWMWA_SYSTEMBACKDROP_TYPE` 的 Mica 系统材质。
- **决策**：
  1. 框架 **PySide6**：与内核同进程、同解释器、同绿色目录（ADR-013），**零 IPC**。
  2. 窗口材质：Win11 走 `DwmSetWindowAttribute(hwnd, 38, DWMSBT_MICA)`（系统原生）；失败回退 `SetWindowCompositionAttribute(ACCENT_ENABLE_ACRYLICBLURBEHIND)`（Win10 可用）。
     **→ 2026-12-10 M5 实测后取消**：本机该路线「API 返回成功、读回值正确，但 DWM 不绘制任何材质」，
     且与 Qt 半透明窗口形态互斥；用户决定**不做 glass**，窗口改为不透明深色面板。见 **ADR-016**。
  3. 视觉：无边框窗口 + 自绘标题栏 + **不透明**深色卡片（原计划为半透明 `rgba`，见 ADR-016）+ 自绘柔和阴影。
- **否决**：
  - **Electron**：+300 MB，与「轻量」直接冲突。
  - **Tauri + WebView2**：CSS `backdrop-filter` 的 glass 上限最高，但引入 Rust 工具链与前后端协议，M5 工作量翻倍。
  - **WinUI 3**：Mica 最纯正，但需拆进程 + IPC。
  - **pywebview**：透明窗口下 WebView2 的 blur 表现不稳定。
- **代价（必须承认，不粉饰）**：
  1. 打包体积从 130–160 MB 升至约 200–250 MB。
  2. 无边框窗口需自行实现拖动、双击最大化、边缘缩放、多显示器 DPI 适配（约 150 行）。
  3. **Apple Liquid Glass 的实时折射无法还原**，只能做视觉模拟（渐变描边 + 高光边缘）。这是平台限制，不是实现缺陷。
- **排期影响**：视觉只影响 M5，不触及内核，故 M5 保持在 M4 之后。

### ADR-015（2026-12-10 M4 实测）：实例化必须走 `CoCreateInstance`，否则「并行」是个假象

- **事实**：`win32com.client.dynamic.Dispatch(CLSID)` 会**附着到已经在跑的 Word**。
  实测连续两次调用拿到同一个 `winword.exe` PID（42184）。后果有两层：
  1. `--workers 2` 的两个 worker 共用同一个 STA 实例，导出被 Word 内部串行化，
     10 个文件跑下来 31.3 s vs 串行 30.7 s——**一点没快**；
  2. 更糟的是任一 worker 收尾清理时会杀掉另一个正在用的实例，对方当场
     `0x800706BE`（`RPC_S_CALL_FAILED`）。
- **决策**：`pythoncom.CoCreateInstance(CLSID, None, CLSCTX_LOCAL_SERVER, IID_IDispatch)`
  + `dynamic.Dispatch(oleobj)`（仍是 late binding，不生成 gen_py 缓存）。
  实测三次调用得到三个不同 PID。
- **代价**：每个会话必付一次 Word 冷启动。`--workers 1` 时整批只付一次，无回归；
  `--workers N` 时付 N 次，由分片摊薄。
- **附带收益**：不再共享用户的 Word 实例——「不误杀用户文档」从兜底策略变成结构保证。
- **验证**：`tests/test_com_sessions.py` 断言两个会话的 `_owned` 不相交，且停掉第一个后
  第二个仍能正常导出。

### ADR-016（2026-12-10 M5 实测 + 决定）：**不做 glass 效果**，窗口为实心深色无边框面板

**背景**：ADR-014 把「Win11 原生 Mica」当作 glass 观感的实现路径。M5 动手后发现这条路在本机
走不通，而且原因不是代码写错——是**窗口形态与材质机制在原理上互斥**，加上本机 DWM 的行为异常。
三条结论全部来自实测（探针 `tools/probe_mica.py` 等，截图见 `notes/m5-acceptance-2026-12-10.md`）：

1. **形态互斥（这是原理问题，换机器也存在）**：
   `DWMWA_SYSTEMBACKDROP_TYPE`（Mica / Acrylic backdrop）只对**不透明的非分层窗口**出图。
   而 Qt 的 `WA_TranslucentBackground` **必然**产生分层窗口——`GetWindowLongW(GWL_EXSTYLE)`
   读回含 `WS_EX_LAYERED(0x00080000)`。分层窗口会被 DWM 跳过合成，材质设了等于没设。
   ⇒ **「Qt 自己半透明」与「系统材质」二者只能取其一**，不是调参能解决的。
2. **本机 DWM 假成功（环境问题，换机器可能不存在）**：
   `DwmSetWindowAttribute(hwnd, 38, DWMSBT_MAINWINDOW)` 返回 `S_OK`，读回
   `DWMWA_SYSTEMBACKDROP_TYPE` 确实是 2，但窗口内像素是**均匀 `#212121`**，
   采样通道极差 < 6（等于一块纯色底，完全没有壁纸色调渗入）。同一时刻系统记事本也无材质，
   `DwmIsCompositionEnabled` 为 True、`EnableTransparency=1`、壁纸路径正常。
   ⇒ 结论是**本机（Win11 build 26300）DWM 接受所有材质 API 却不绘制任何材质**，
   属环境限制，不是实现缺陷。`DWMSBT_TRANSIENTWINDOW`（原生 Acrylic）表现完全一致。
3. **Win10 回退路线同样无效果**：`SetWindowCompositionAttribute(WCA_ACCENT_POLICY,
   ACCENT_ENABLE_ACRYLICBLURBEHIND)` 返回 True，肉眼与像素采样均无模糊。
   （该路线的 `GradientColor` 是 **AABBGGRR**，不是 RGBA——写错不会报错，只会颜色诡异。）

**决策（最终，2026-12-10 用户决定）**：**glass 效果不做**。窗口 = 无边框 + 不透明深色底
（`WINDOW_BG` alpha **255**）+ 自绘圆角（16 px）+ 1 px 半透明描边 + 顶部极淡高光渐变
+ SHADOW 层柔和阴影。观感靠**形体**（圆角、描边、受光渐变、投影）而不是透明度。

**为什么连「自绘半透明」也不要**（中间态曾实现并跑通）：它唯一的效果是把壁纸色调以约 3.5%
渗进窗口，**没有模糊、没有去饱和**。而代价是可测量的：透出 6%（alpha 240）时，窗口压在
白色文档上就已出现「文件名字发灰发花」；收到 3.5%（alpha 246）只是缓解，不是消除。
用可读性换一层几乎看不出的染色，不划算——**这不是"没做出来"，是判断不值得做**。

**`WA_TranslucentBackground` 仍然保留**，但目的变了：只为让窗口矩形的四个角与阴影留白
合法透明（不开它 Qt 会把整个矩形填成不透明黑，圆角变直角、阴影没地方画）。底色是不透明的，
所以不会出现"白底透亮"的问题。

**材质探针保留但不进交付包**：`tools/mica_probe.py`（原 `gui/mica.py`），`apply(window, prefer="auto"|"mica"|"acrylic"|"wca")` 完整可用，
留给将来确认支持材质的机器再评估。它是唯一能在窗口背后**真模糊**的路线（Win10 的
`SetWindowCompositionAttribute`），而 DWM 的两种 backdrop 都只采样壁纸、Mica 本身还不透明。

**判据（怎么确认材质到底生效没有，留给将来用）**：只读 API 返回值会得到**假阳性**
（本次就是被"设置成功"骗了两轮）。必须用**系统截图**（`PIL.ImageGrab`，不是 Qt `grab()`——
后者拿不到 DWM 合成结果）取窗口内采样点，看是否真被壁纸染色。附带教训：桌面上常驻的
资源管理器/Word 会盖住采样区，必须先 Win+D 露桌面，否则截到的是白底文档，得到"左右完全
一致"的假阴性（第一版探针就是这么错的，见 `tools/probe_translucent.py` 注释）。

**代价（承认）**：没有材质、没有背景模糊、不随壁纸变化——就是一块干净的深色面板。
与 macOS Liquid Glass 的差距是平台与取舍共同决定的，交付说明里如实写（§9 第 10 条）。

**否决**：
- *强制不透明窗口换取 Mica*：本机不出图 → 得到一块纯色，观感还不如现在。
- *`QGraphicsBlurEffect` 伪造背景模糊*：只能模糊 Qt 自己画的像素，模糊不到窗口背后的桌面。
- *`QGraphicsDropShadowEffect` 做投影*：对**顶层窗口**无效（无 parent 可绘制），
  所以阴影是 `paintEvent` 里叠多层极低 alpha 圆角画出来的。

### ADR-017（2026-12-10 用户定稿）：界面只留「选输入 + 两个方向键」，其余全部收进默认值

**背景**：M5 第一版把内核的每个开关都摆到了界面上——模式下拉框（自动/仅 PDF/仅 DOCX）、
并行进程数、质检指标开关。每个都能被用户点，但每个都需要先解释才知道该不该动。
实测截图里，输入卡占了 5 行、结果表 8 列，一屏能读到的文件不足 10 行。

**决策（四件事）**：

1. **方向用两个按钮，不用下拉框**：
   `DOCX → PDF` 与 `PDF → DOCX` 各一个，点哪个就是哪个方向。下拉框的问题是
   「自动分派」这种选项要求用户先理解分派规则，而按钮本身就是规则。
   - 按钮按各自方向的**文件数**启停：目录里没有 pdf 时 `PDF → DOCX` 就是灰的，
     不需要点了才知道没东西可转。
   - 反方向的输入**不产生 `wrong_direction` 跳过项**：用户点的是「转这些 pdf」，
     同目录里的 docx 不是错误，只是这一轮不参与。给它们记「跳过」会把表格刷满噪音。
2. **输入支持「一个文件夹」或「多选具体文件」**：两个按钮并列（`选文件…` / `选文件夹…`），
   都走同一个入口 `set_sources(list[Path])`——界面显示的输入与真正拿去规划的输入是
   同一份状态，不存在「输入框里的字」和「实际扫描的路径」两套。
   - 「包含子文件夹」只在选文件夹时可勾，选文件时置灰（对文件没有意义）。
   - 多选文件时跨目录是允许的：`common_root()` 取公共父目录，相对结构照常保持。
3. **并行度不外露**：`--workers` 是内核能力，不是使用者的决定。GUI 按规模自动定：
   DOCX 少于 8 份或核数少于 8 → 单进程；< 40 份 → 2；更多 → `min(3, cores/4)`。
   依据是 M4 实测（2 进程 1.40×，但每个 worker 多付一次 Word 冷启动约 3 s）。
4. **质检常开**：`qc_enabled` 恒为 True。质检正是这个工具区别于「手动另存」的地方，
   提供一个「关掉更快」的开关只会让人关掉之后抱怨「不知道怎么判断保真」。

**结果表的取舍**：
- **删掉「引擎」列**：引擎是整批同一个值，放右上角一次就够；每行重复一遍只会挤窄表格。
- **备注只放短标签**（`空文件` / `需密码` / `无文本层` / `打不开` / `缺字体` / `文本偏少`），
  完整原因在 tooltip 与双击详情里。第一版把 `empty_file: 0 字节，没有可转换的内容`
  整句塞进单元格，一屏只能读三行。
- **未开始的行整行留白**，不铺 5 个 `-`。

**代价**：批量里「只转某个子集」这件事，现在只能靠先选文件来实现（不能用「跳过某一类」）。
对个人工具来说可接受——真要精细控制，CLI 的 `to-pdf` / `to-docx` 子命令与 `--dry-run` 还在。

---

### ADR-018（2026-12-10 M6 实测）：绿色版运行时默认 embeddable；可选换官方安装版 exe 缩短 GUI 启动

**背景**：ADR-013 定的绿色目录版用官方 `python-3.13.14-embed-amd64.zip` 作运行时。
打包产物本身跑得通（`doctor`、两侧转换、GUI 全绿），但**双击到窗口出现要 11.9 s**，
稳定复现、非缓存问题。

**定位过程**（每一刀都是实测，不靠猜）：
1. 分段计时：慢点全在 `QApplication` 构造（9.85 s），其余 < 1 s。
2. 交叉实验：**换解释器不换依赖 / 换依赖不换解释器** → 同一套依赖换标准解释器立刻从 8.3 s 降到 4.4 s，
   证明与 `lib/` 无关。裸 `python -c pass`：embeddable 0.178 s，标准版 0.586 s——**解释器启动反而更快**。
3. 逐项排除：标准库 zip vs 解压目录、字体引擎（gdi/freetype）、DPI 感知、darkmode、OpenGL 后端、
   COM 预初始化、`QCoreApplication`（0.2 s）、`qwindows.dll` 裸加载（0.02 s）——全部不是。
4. 进程模块 diff：两边加载的图形 DLL 完全相同。
5. **决定性实验**：同目录、同 `_pth`、同 DLL、同 PySide6，只换 `python.exe` → 8.7 s vs 4.4 s。
   差异全在 exe 本身的 PE 头/manifest，与代码和依赖无关。

**决策**：
- **默认仍是官方 embeddable**（可复现、不依赖本机装没装 Python）。
- 提供 `tools/build_dist.py --native-python <dir>` 可选开关：把官方**安装版**的
  `python.exe / pythonw.exe / python313.dll / python3.dll` 覆盖进产物（要求同为 3.13）。
  本机实测后 GUI 稳定 **6.5–7.1 s**（省约 5 s），CLI 冷启动两者都是 ~0.18 s（无差别）。
- 替换只影响 GUI 启动观感；**不改变任何转换行为**，替换前后 doctor / 两侧转换 / 界面截图全部一致。

**代价**：选了 `--native-python` 的产物，其运行时不再是"纯 embeddable zip"，重新构建时需本机有
同版本官方安装版 Python。因此该开关是**构建者的本地优化**，不是交付契约；没有它的机器照样能构建出可用产物。

**否决**：把本机路径写死进构建脚本（换台机器就断）；为省 5 s 改用 PyInstaller（自解压与 Defender 误报，见 ADR-013）；
给 embeddable exe 手工注入 manifest（收益与维护成本不匹配）。

---

### ADR-019（2026-12-10 M6 追加）：轻量原生启动器 `docconv.exe` 取代 bat 作首选入口

**背景**：`docconv.bat` 只是启动器（cd + 切 UTF-8 + 调 runtime），但双击会闪黑框，观感不像正规程序。
用户要求"搞成 exe"，同时明确优先级是**启动速度**而非单文件分发。

**决策**：
- 编译一个 **Windows GUI 子系统的原生 exe**（`tools/docconv_launcher.rs`，CI 用 MSVC 静态 CRT
  构建约 **0.37 MB**；早期本地 GNU 工具链构建为 4.87 MB，体积差异来自链接方式，与功能无关），
  双击无黑框。无参数时 `CreateProcess` 拉起 `runtime/pythonw.exe -m docconv.gui`；
  带参数时拉起 `runtime/python.exe -m docconv.cli`，子进程继承 stdio，输出与退出码正常透传。
- **仍保留绿色目录形态**：exe 只是入口，runtime/lib/src 在旁边。不做单文件自解压（ADR-013）。
- `docconv.bat` 保留为等价备选（某些系统对未签名 exe 更敏感时可用）。

**为什么用 Rust 直编而不是 PyInstaller / cargo**：
- PyInstaller 单文件启动要先自解压 100+ MB，比现在更慢且 Defender 误报（ADR-013 已否决）。
- 本启动器只用 `GetModuleFileNameW` + `MessageBoxW` 两个 Win32 API，**无任何 crate 依赖**。
  用 `rustc +stable-x86_64-pc-windows-gnu -O -C target-feature=+crt-static` 直接编译，
  绕开本机沙箱删除拦截（cargo 清理临时目录会挂起）与 msvc 工具链缺失（见工作区记忆）。
- 编译进构建脚本为可选步骤 `--launcher`：没装 rustc 时只警告不阻断，`docconv.bat` 仍可用。

**启动速度的实测边界**（用户关心，写清楚能改与不能改）：
| 环节 | 耗时 | 能否优化 |
|---|---|---|
| Python 解释器 + 包导入 | 0.23 s（优化后） | `session.py` 把 `pipeline`/`qc.report` 改延迟导入，**从 1.26 s 砍到 0.39 s** |
| `QApplication(qwindows)` 构造 | **4.09 s** | ❌ Qt 平台插件内部，offscreen 仅 0.02 s；字体引擎/DPI/OpenGL/COM 全排除过 |
| MainWindow 构造 + show | 1.19 s | 控件自绘成本，无明显浪费 |
| 启动器额外一层进程 | ~0.3 s | 原生 exe 本身毫秒级，主要是等子进程 |

双击到窗口稳定 **7.05 s**（3 次：7.05 / 7.32 / 6.61）。

**根因已定位（2026-12-10 晚，推翻上表「Qt 平台插件」的归因）**：4 s 不在 Qt，而在
`GetDesktopWindow()` **首次调用固定 ~3.5 s**（第二次 0 ms；进程级一次性窗口站初始化）。
证据：①tkinter `Tk()` 4.3 s、②原生 Rust 直接调 Win32 `GetDesktopWindow()` 3.66 s、
③`QApplication` 预热该 API 后从 3.85 s 降到 0.45 s（但预热本身 3.5 s，总时间不变）、
④预热与 Qt import 并行只重叠 0.02 s（桌面锁串行）、⑤沙箱内外一致。
疑似公司终端的应用注入/DLP 代理所致（机器上装有三类终端管控进程，具体产品名略），
要根治只能找 IT 关闭注入。

**因此换 GUI 框架、自己写 Win32 界面、常驻预热进程都不能消除这 4 s**；用户已明确选择保持现状，
此路关闭。上一版 ADR 中「Qt 平台插件」的表述属当时的定位误差，保留上表原始测量值作为历史记录。

**代价**：exe 未签名，首次运行可能被 SmartScreen 提示"未知发布者"（bat 不会）。README 已写明备选路径。

### ADR-020（2026-12-10 M6 追加）：自解压安装包 + 快捷方式

**背景**：绿色目录版交付后用户提出「安装后有桌面/开始菜单快捷方式」，T6.6（原按无需求跳过）重开。
本机无 Inno Setup；下载官方安装包后静默安装被安全策略拦截，不能依赖外部安装工具。

**决策**：自研轻量安装器 `tools/docconv_setup.rs`（Rust 直编、GUI 子系统、无第三方 crate）：
- `tools/make_payload.py` 把绿色目录压成 `payload.zip`（422 MB → 152.7 MB，deflate level 6）；
- `tools/build_installer.py` 把 payload 追加到 exe 尾部 + 32 字节索引（magic + 偏移 + 长度），
  产物 `dist/docconv-setup.exe` 约 **142 MB**（2026-12-16 CI 构建实测 141.8 MB；体积随依赖版本浮动），
  双击自解压，无外部依赖、无需管理员权限；
- 安装到 `%LOCALAPPDATA%\Programs\docconv`，创建桌面 + 开始菜单 3 个快捷方式
  （GUI / CLI），HKCU 写标准卸载项（设置→应用可见），生成 4.7 MB 轻量 `uninstall.exe`；
- 绿色目录版继续保留，两种交付形态并存。

**关键实现约束（都踩过坑）**：
1. 注册表用 Win32 `RegCreateKeyExW` / `RegSetValueExW` 直写，不启动 `reg.exe`
   （本机程序黑名单拦截，无法绕过）。
2. 路径一律环境变量优先（`LOCALAPPDATA` / `APPDATA`），不依赖 `SHGetKnownFolderPath`
   （受限会话下它返回真实用户路径，隔离环境会指错地方）。
3. `IShellLinkW` vtable 必须按 shobjidl_core.h 顺序：`SetWorkingDirectory` 在 slot 9、
  `SetArguments` 在 slot 11、`SetIconLocation` 在 slot 17、`SetPath` 在 slot 20；
  用 `usize` 槽 + `mem::transmute` 按索引调用，不要手写结构体字段顺序（曾把 `SetPath` 放在 slot 5，
  实际打到 `SetIDList`，生成损坏的 `.lnk`）。
4. `uninstall.exe` 是安装器 exe 去掉尾部 payload 的前缀（4.7 MB），从自身截取生成。

**卸载修复（2026-12-10 二次修订，取代原"需手动删目录"限制）**：原实现两个缺陷——
①注册表 `UninstallString` 只有 `uninstall.exe` 路径、不带 `--uninstall`，`main()` 只认参数，
导致双击/设置里点卸载误走安装分支报 `no payload trailer`；
②卸载用 `spawn` 起 temp 副本后立即返回弹窗，副本异步删 5000+ 文件要 1–3 分钟，
用户看到"已卸载"时程序还在，且副本删到自身时被文件锁卡住。
修法：`main()` 按 **exe 文件名**识别卸载（不依赖参数）；注册表卸载命令补 `--uninstall`；
卸载器先把自身 `rename` 出目标目录（Windows 允许重命名运行中的 exe，不允许删除），
再用 `status()` **同步等** temp 副本删完，由副本弹窗——弹窗出现时目录已清空；
逐文件删除 + 只读属性清除 + `MoveFileExW(MOVEFILE_DELAY_UNTIL_REBOOT)` 兜底。
隔离环境闭环实测：安装 5893 文件 → 无参数卸载 → 命令返回时目录不存在、3 个快捷方式全清。

**验证**（隔离 `%LOCALAPPDATA%` / `%APPDATA%` / `USERPROFILE` 环境）：安装 exit 0、
5893 项解压完整、`docconv.exe doctor` 全绿；三个 `.lnk` 经 COM 读回目标/参数/工作目录全部正确；
卸载清理快捷方式与注册表项正常。

### ADR-021（2026-12-10，2026-12-11 改版 v2）：程序图标

**v2 构图（当前）**：对齐 Windows 圆角方块图标风格（扁平底板 + 实心白色图形），语义直接摆在画面上
—— 左「PDF 文档」（白纸 + 红色底带白字）、右「DOCX 文档」（白纸 + 蓝色底带白字），中间白色粗双向
箭头。底板靛蓝 `#4C46E8` → 紫 `#7A3BEF` 竖向渐变 + 左上柔光 + 底部压暗 + 外圈 34/255 白描边。
选蓝紫而非蓝/青：白纸把底板色与红蓝色带隔开，两者不打架；纯蓝底会与 DOCX 蓝撞色。

**v1 构图（已废弃）**：深色圆角底 + 单张白色折角文档 + 青色条 + 白色双向箭头。语义靠"色条"暗示，
不如 v2 的左右双文档直观。

**方案**：程序化绘制（`assets/make_icon.py`，按尺寸 4/6/8 倍超采样），不用生成式图片：
图标要求 16–256 全尺寸锐利、可重建、可微调。质感靠三层：底板渐变 + 柔光、文档向右下柔和投影、
色带顶部内高光 + 箭头投影。

**小尺寸单独渲染（关键）**：不做无脑缩放。`<=24px` 双文档退化为「左红竖条 + 白箭头 + 右蓝竖条」
（该尺寸画两张纸只剩色斑）；`25–48px` 保留双文档与色带，去掉文字线与色带内文字，箭头加厚；
`>=64px` 完整细节（文档文字线 + "PDF"/"DOCX" 白字）。ICO 手工拼装（9 个尺寸各存 PNG 条目），
避免 Pillow 单图缩放导致小尺寸失真。

**分发路径**（同一份 .ico 三处复用）：
- `docconv.exe` / `docconv-setup.exe`：`windres tools/*.rc -O coff -o *.o`，再
  `rustc -C link-arg=*.o` 链接进去（**不能**把 .o 当位置参数，rustc 会报 multiple input filenames）；
  `.rc` 同时写 VERSIONINFO，右键属性可见。
- GUI：`gui/main.py::_app_icon()` 优先加载 `src/docconv/assets/docconv.ico`，缺失才退回自绘 AppMark。
- 快捷方式：`IconLocation` 指向 `docconv.exe`，系统自动取 exe 内图标，桌面与开始菜单视觉统一。

**踩坑**：①`.rc` 为 UTF-8 时必须写 `#pragma code_page(65001)`，否则 windres 按 GBK 读，
中文 FileDescription 变乱码；②`Add-Type` / `WScript.Shell` 被安全策略拦，改用 pywin32
`ExtractIconEx` + `GetFileVersionInfo` 验证。

**验证**：两个 exe 各 `ExtractIconEx` 返回 1 组图标、VERSIONINFO 中文正常；`QIcon` 识别 9 个尺寸；
隔离安装后三个快捷方式 `IconLocation` 均指向 `docconv.exe`，安装目录含 `assets/docconv.ico`。
v2 追加：直接解析 PE 资源表 `RT_GROUP_ICON`（`LoadLibraryExW(LOAD_LIBRARY_AS_DATAFILE)` +
`FindResourceW`），确认两 exe 的图标组均为 9 项
`16/20/24/32/40/48/64/128/256`——注意 `QIcon(exe路径)` 在 Qt6 下对 PE 图标返回空，不能用作判据。

---

## 2. 架构

```
CLI (argparse)
   │
   ├─ doctor: 环境探针 → 探测链 → 打印可用引擎与实际接管者
   │
   └─ pipeline: 任务分发
         ├─ docx2pdf 管线 ─→ engines/docx2pdf.py ─→ WordEngine / WpsEngine
         └─ pdf2docx 管线 ─→ engines/pdf2docx.py  ─→ Pdf2DocxEngine / DoclingEngine
                                  │
                                  └→ qc/metrics.py ─→ qc/report.py
```

**分层原则**：管线只管「顺序与失败隔离」，引擎只管「转换一件事」，质检只读产物，`view.py` 只做「结论 → 人看的字」。

**展示口径只有一份**：页数 `22/22 !`、表格 `源/产物`、一致率百分比、CJK 定宽对齐统统在
`view.py`。CLI 与 GUI 各写一遍曾导致同一份结果在两处显示不同（改一处忘一处），
所以任何新的显示规则都加在这里，前端只调用。

### 2.1 目录结构

```
docconv/
├── docs/
│   ├── design.md              # 本文：架构与 ADR
│   ├── purpose.md             # 目标与非目标（G1–G5）
│   └── task.md                # 里程碑拆解与验收记录
├── notes/                     # 逐里程碑实测数据（字体/并行/体积/真实文档验收）
├── README.md                  # 使用者向：怎么装、怎么跑（M4 产出）
├── requirements.txt
├── config.toml
├── pyproject.toml             # 元数据真源：动态版本、依赖、入口点、pytest / ruff 配置
├── docconv.bat                # 双击入口：激活 .venv 后调 cli
├── src/docconv/
│   ├── __init__.py
│   ├── cli.py                 # 参数解析、退出码（薄壳：规划/执行/出报告全部转给 session）
│   ├── view.py                # ★ JobResult → 展示文本：CLI 与 GUI 共用的唯一一份口径
│   ├── session.py             # ★ CLI 与 GUI 共用的唯一路径：Plan / build_plan / execute / finalize
│   ├── pipeline.py            # 调度、失败隔离、进度、停止检查点
│   ├── pool.py                # 多 worker 子进程并行、优雅收尾、取消
│   ├── models.py              # Job / JobResult / Metrics 数据类
│   ├── config.py              # 读 config.toml + CLI 覆盖
│   ├── engines/
│   │   ├── com_word.py        # COM 实例化 + 身份校验 + 生命周期
│   │   ├── docx2pdf.py        # DOCX→PDF 适配器
│   │   └── pdf2docx.py        # PDF→DOCX 适配器（含 docling 分支）
│   ├── qc/
│   │   ├── metrics.py         # 指标计算
│   │   ├── text.py            # 文本层提取与相似度
│   │   └── report.py          # JSON / CSV / 控制台表格
│   ├── gui/                   # M5，与内核同进程、零 IPC（ADR-014）
│   │   ├── main.py            # 进程入口：Fusion + 字体 + QSS + 日志落盘
│   │   ├── frameless.py       # GlassWindow：圆角自绘、阴影、边缘缩放、Aero Snap
│   │   ├── theme.py           # 色板 + 全部 QSS
│   │   ├── widgets.py         # 标题栏、AppMark、WinButton、Card、StatusDelegate
│   │   ├── model.py           # ResultsModel：按任务铺开、原地 dataChanged
│   │   ├── worker.py          # RunWorker：QObject + Signal 跨线程回主线程
│   │   └── window.py          # MainWindow：输入卡 / 结果卡 / 停止 / 打开输出
│   └── util/
│       ├── paths.py           # 输入展开、相对结构、重名策略
│       ├── fonts.py           # 缺失字体名单
│       └── procs.py           # COM 进程采集与残留清理
├── tests/
│   ├── golden/                # 黄金样本，每例一个目录
│   │   └── case_001_notice_form/
│   │       ├── src.docx
│   │       ├── expected.json  # 人工标注的页数/表格行列
│   │       └── notes.md
│   └── test_*.py
├── tools/                     # 探针与验收脚本（不进交付目录）
│   ├── probe_*.py             # 环境/引擎/材质/壁纸实测（含原仓库根的 7 个引擎探针）
│   ├── mica_probe.py          # 窗口材质探测（Win11 Mica / Acrylic / WCA），不进交付包（ADR-016）
│   ├── shot_gui.py            # 截系统图（PIL.ImageGrab）核对布局、圆角与阴影
│   └── e2e_gui.py             # 离屏 GUI 端到端（QTest 点击流）
└── out/                       # 默认输出根目录
```

### 2.2 数据契约（`models.py`）

```python
class JobKind(StrEnum):
    DOCX2PDF = "docx2pdf"
    PDF2DOCX = "pdf2docx"

class Status(StrEnum):
    OK = "ok"; FAILED = "failed"; SKIPPED = "skipped"

@dataclass(frozen=True)
class Job:
    src: Path
    dst: Path
    kind: JobKind
    rel: Path            # 输入根下的相对路径，用于保持结构

@dataclass
class JobResult:
    job: Job
    status: Status
    engine_used: str | None      # "word" | "wps" | "pdf2docx" | "docling" | None
    duration_s: float
    metrics: dict[str, float | int | bool]   # 见 §7（页数为 int，pages_match 为 bool）
    warnings: list[str]
    error_stage: str | None      # probe|open|convert|save|qc
    error_type: str | None
    error_message: str | None
    reason: str | None           # skipped 的原因，如 no_text_layer
```

`JobResult` 是唯一的对外产物契约。报告层只读它，不回头查文件系统。

---

## 3. 引擎接口

### 3.1 COM 引擎生命周期（关键实现细节，照着写）

> 实现文件：`src/docconv/engines/com_word.py`。下面为口径说明，实际代码以该文件为准。

```python
# 1) 实例化：CLSID 优先（late binding，ADR-013），失败降级到 WPS 独立 ProgID
WORD_CLSID = "{000209FF-0000-0000-C000-000000000046}"
WPS_PROGID = "KWps.Application"        # 不是 "Word.Application"，理由见 ADR-002

def _new_app(prefer="auto"):
    try:
        return win32com.client.dynamic.Dispatch(WORD_CLSID)   # 实测 3/3 拿到真 Word
    except Exception:
        if prefer == "word":
            raise
    return win32com.client.dynamic.Dispatch(WPS_PROGID)       # 明确指定，不猜

# 2) 身份校验，只看 Path（WPS 的 Name 也自称 Microsoft Word）
def _identify(app) -> str:
    p = str(getattr(app, "Path", "") or "").lower()
    if "microsoft office" in p or "winword" in p: return "word"
    if "kingsoft" in p or "wps" in p:             return "wps"
    return "unknown"

# 3) 必设开关
app.Visible = False
app.DisplayAlerts = 0            # wdAlertsNone，否则会弹窗卡死
app.AutomationSecurity = 3       # msoAutomationSecurityForceDisable，禁宏
```

**进程卫生（2026-12-10 M4 实测修订）**：判据从「PID 差集」改为「**归属集合 + 可见窗口过滤**」。

- 会话创建实例时只记下**那一次**新增的 PID（`pre = snapshot(); new_app(); owned = now - pre`），
  收尾只结束 `owned` 里还活着的。**不能**用「批处理开始后的差集」：多进程下 worker A 的基线里
  没有 worker B 稍后拉起的 Word，A 收尾就把它杀了，B 后续导出拿到坏代理——100 份并行实测里
  表现为一条 `AttributeError: Open.ExportAsFixedFormat`，看着像导出模块的 bug，其实是被断了后路。
- 兜底清理（进程池收尾 / Ctrl+C）只杀**没有可见顶层窗口**的宿主进程：automation 拉起的 Word
  是隐藏的，用户双击打开的有窗口。宁可漏杀一个孤儿，也不误杀用户未保存的文档。
- 实例化改用 `CoCreateInstance`（见 ADR-015）后，每个会话都是自己的进程，「绝不共享」从
  「靠差集兜底」变成结构保证。

**收尾方式（2026-12-09 M3 实测修订）**：**不调用 `Quit()`，也不调用 `pythoncom.CoUninitialize()`**，
代理交给模块级 `_LEAKED` 持有到进程退出，Word 进程由上面的归属清理结束。原因：

- automation 启动的 Word 在最后一个文档 `Close` 后会自行退出；此后 `Quit()` / 代理 `Release` /
  `CoUninitialize()` 三者任一都会向已死服务端发 RPC，抛 **0x800706be**（`RPC_S_CALL_FAILED`）。
  这是 Windows SEH 异常，`try/except` 接不住，开了 `faulthandler`（pytest 默认开）就会打印
  「Windows fatal exception」并以线程栈刷屏——实测三种写法逐一复现，**只有不碰它才消失**。
- 代价是每个会话泄漏 1 个 Application 代理（几十字节），文档全程 `ReadOnly`，强杀不丢内容。
- 实测：连续 15 轮会话，`winword.exe` 残留 0，无 fatal 输出。

### 3.2 DOCX→PDF 导出

```python
doc = app.Documents.Open(
    FileName=str(src),
    ConfirmConversions=False,
    ReadOnly=True,
    AddToRecentFiles=False,
    Visible=False,
)
# 域与目录必须先更新，否则 PDF 里是旧页码/旧目录
doc.Fields.Update()
# ★ 页眉页脚是独立 story，Document.Fields 不含它们（2026-12-09 实测）
for sec in doc.Sections:
    for hf in (sec.Headers, sec.Footers):
        for i in range(1, hf.Count + 1):
            hf.Item(i).Range.Fields.Update()
for toc in doc.TablesOfContents:
    toc.Update()

doc.ExportAsFixedFormat(
    OutputFileName=str(dst),
    ExportFormat=17,              # wdExportFormatPDF
    OpenAfterExport=False,
    OptimizeFor=0,                # wdExportOptimizeForPrint —— 打印质量优先
    Range=0,                      # wdExportAllDocument
    Item=0,                       # wdExportDocumentContent
    IncludeDocProps=True,
    KeepIRM=True,
    CreateBookmarks=1,            # wdExportCreateHeadingBookmarks
    DocStructureTags=True,        # 保留结构标签，便于后续抽取与无障碍
    BitmapMissingFonts=True,      # 保留，但实测不生效，不得作为外观保证（ADR-010 修订）
    UseISO19005_1=False,
)
```

**字体预检（ADR-010 修订，必须实现）**：`Documents.Open` 之后、`ExportAsFixedFormat` 之前，收集文档声明的字体名，
与 `app.FontNames` 比对，缺失项写入 `warnings`（`missing_font: <name>`）。判定口径与映射表见 ADR-010。

**域更新的 story 边界（2026-12-09 实测，必须照此实现）**：

Word 的域按 **story**（文本故事）分区，`Document.Fields` 只覆盖**主文档**那一个 story。实测 FAT 附录：

| 位置 | 域 | `doc.Fields.Count` 是否计入 |
|---|---|---|
| 正文 | `EQ \F(P2-P1,10)` 公式域 ×1 | **是**（Count = 1） |
| 页脚 | `PAGE`、`NUMPAGES` ×2 | **否** |

因此：

1. **页眉页脚必须单独更新**，否则放在页眉页脚的 `REF` / `SEQ` / `DATE` 域会把旧值印进 PDF。实现见上（逐节逐区域）。
   任一项失败不阻断转换——WPS 对 `Sections.Headers` 支持不全。
2. **`PAGE` / `NUMPAGES` 不需要更新**。它们属于**渲染期自动求值**的域，Word 在导出时重算。
   实测反证：该文档 `footer2.xml` 缓存的是 `6 of 48`（抽出前的旧上下文），不做任何 `Fields.Update` 直接导出，
   PDF 仍显示 `1 of 22` / `22 of 22`，且与「更新域」版全文相似度 **1.0000**。
   所以「页码旧值会漏进 PDF」这个担忧**只对 TOC 成立，对 PAGE/NUMPAGES 不成立**。
3. **`TOC` 必须更新**：它靠扫描标题重建条目，不会自动求值。本样本 `TablesOfContents.Count = 0`（无目录），
   所以 `Fields.Update` 在这份文档上实为 no-op——**但不能因此删掉**，有目录的文档会立刻露馅。
4. **正文里的 `(Page   of    )` 可能是纯静态文本**，不是域。Word 不会填，工具也不该填。
   这类空白属文档模板缺陷，应在质检里报出（`static_page_slot`），由人工补。

**WPS 兼容分支**：WPS 对 `ExportAsFixedFormat` 的长参数列表支持不完整，可能抛 `TypeError` 或静默忽略后几个参数。适配器按 `engine_used` 分支处理——WPS 走精简参数 `doc.ExportAsFixedFormat(str(dst), 17)`，失败再退 `doc.SaveAs(str(dst), FileFormat=17)`。两者都失败才记 `error_stage = convert`。

> 实测（2026-12-09，WPS v12.1.0.28043）：两参数版 `ExportAsFixedFormat(dst, 17)` **直接成功**，不需要 `SaveAs` 兜底。长参数列表未在 WPS 上测试（按 ADR 保持精简参数，不冒险）。

**finally**：`doc.Close(False)` → 复用模式下不 `Quit`；本批结束后 `app.Quit()` + 差集清理。

### 3.3 PDF→DOCX 导出

四步固定顺序，**不可调换**：探针 → 引擎 → 产物修正 → 产物核对。探针必须在引擎之前，
否则加密/扫描件会让引擎抛一堆无意义的内部异常。

```python
# 1) 探针（见 ADR-006）：needs_pass / permissions / 文字层 / 图片占比
# 2) 引擎
from pdf2docx import Converter
cv = Converter(str(src))
cv.convert(str(dst), start=0, end=None, multi_processing=False,
           connected_border_tolerance=1.0)     # ADR-005 第 1 条，不能用默认 0.5
cv.close()

# 3) 产物修正（两个都必须做，原因见下）
relax_row_heights(dst)          # EXACTLY → AT_LEAST
normalize_section_margins(dst)  # header/footer distance → 0

# 4) 产物核对（PyMuPDF 抽表 + python-docx 读表，比个数与形状）
```

- `multi_processing=True` 在小文件上反而更慢且偶发崩溃，**默认 False**。
- docling 分支：`DocumentConverter().convert(src)` 后 `doc.save_as_docx(dst)`，接口同名，按 `engine_pref` 分派。
  **该路径在本机未实测**（未装 docling，约 2GB），只验证了"未安装时给出安装提示而非崩溃"。

#### 产物修正一：固定行高 → 最小值

pdf2docx 把行高写成 `EXACTLY`。**后果不是排版略差，是编辑后内容静默消失**：
13×6 表单第 5 行固定 23.9pt，往单元格追加一句话后导出 PDF，追加内容只显示前 6 个字，
后半句整段不见，Word 不报错也不提示。PDF→DOCX 的用途就是"转出来编辑"，
这个缺陷直接废掉主要用途。

```python
from docx.enum.table import WD_ROW_HEIGHT_RULE
for table in d.tables:
    for row in table.rows:
        if row.height_rule == WD_ROW_HEIGHT_RULE.EXACTLY:
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
```

`AT_LEAST` 是"至少这么高"：不加内容时版式完全不变（高度不会缩），加了内容才撑开。

#### 产物修正二：页眉页脚距离 → 0

pdf2docx 不设 `header_distance` / `footer_distance`，Word 用默认 **1.27cm**。
正文起点取 `max(top_margin, header_distance + 页眉高)`，而 pdf2docx 生成的页眉是
**空段落也有行高**，于是正文被推到约 1.87cm，而 top_margin 只有 0.75cm——每页白扔 1.1cm。

22 页的 FAT 附录每页都顶满，余量不足 2pt，页脚那块（约 1cm）整块被推到下一页 →
**每节翻一页，22 页变 44 页**。调整值每差 0.1cm 就在 22/24/27/29/44 页之间跳变（级联效应）：

| header/footer distance | 闭环页数 |
|---|---|
| 1.27cm（默认） | 44 |
| 0.50cm | 44 |
| 0.40cm | 29 |
| 0.20cm | 27 |
| 0.10 / 0.00cm | 24 |

**只动页眉页脚距离，不动 top/bottom/left/right 页边距**——那些是 pdf2docx 从 PDF
内容边界量出来的，改了会真的改变版面比例。页眉为空，距离设 0 不会把任何内容裁到
不可打印区。修正后 44 → 24 页（源 22 页，+9%，差额来自列宽失真导致的换行增多）。

---

## 4. 批处理

### 4.1 输入展开

- `to-pdf` / `to-docx` 接受文件路径或目录；`batch` 接受文件或目录并**按扩展名自动分派**
  （`.docx`/`.docm`→PDF，`.pdf`→DOCX）。
- `--recursive` 递归；默认只扫一层。
- 忽略：`~$*` 开头的 Office 临时文件、`.venv`、隐藏文件，以及**本次的输出目录**
  （按解析后的绝对路径排除，不按名字——否则用户有个正经输入目录叫 `out` 就被整棵跳过）。
- **不静默丢弃**：不能转的输入一律变成 `skipped` 并给出原因，进报告。
  显式点名的文件（用户在命令行里写了它）**任何**扩展名都要有归宿；
  目录扫描只认同名族（`.docx/.docm` + `.doc/.dot/.wps/.rtf/.odt`），
  混在盘里的 `.xlsx` 不生成条目，否则一个共享目录能刷出几百条无关记录。

| reason | 含义 | 处置提示 |
|---|---|---|
| `legacy_doc` | `.doc`/`.wps`/`.rtf`/`.odt` 等旧格式 | 先在 Word/WPS 里另存为 `.docx` |
| `empty_file` | 0 字节 | 文件本身是空的 |
| `wrong_direction` | `.pdf` 交给了 `to-pdf` 之类 | 换对应的子命令 |
| `not_found` | 路径不存在 | 检查拼写/盘符 |
| `password_protected` | PDF 需要打开密码 | 先解密 |
| `no_text_layer` | 扫描件，无文字层 | 需 OCR，不在本工具范围 |

### 4.2 输出命名

- 保持输入相对结构：`IN/B/x.docx` → `OUT/B/x.pdf`。
- `--flat` 时可展平，但重名必须加序号，绝不覆盖。
- 同名冲突：`x.pdf` 已存在 → `x_1.pdf`，并在报告 `warnings` 记 `name_collision`。
- **同批内也要查重**：`--flat` 下 `a/x.docx` 与 `b/x.docx` 都算出 `out/x.pdf`，
  而规划阶段磁盘上还没有这个文件——只看磁盘会让两个任务写同一个路径，后者覆盖前者。
  故规划时用内存集合 `taken` 占位（实测：不占位时 26 个产物只剩 13 个）。

### 4.3 失败隔离

```
for job in jobs:
    try:
        result = convert(job)          # 内部自带 finally 清理
    except Exception as e:
        result = JobResult(status=FAILED, error_stage=..., ...)
    results.append(result)
    print_progress(result)             # 每完成一个立即输出一行，不攒到最后
```

- 引擎实例被判定为「中毒」（连续 2 次在 `open` 阶段抛 COM 错误）→ 重建实例一次；仍失败则该文件 FAILED，整批继续。
- Ctrl+C / Ctrl+Break：捕获 `KeyboardInterrupt`，结束本会话创建的宿主进程，以退出码 130 结束，不留僵尸 Word。
  **CPython 只为 SIGINT 装了 `default_int_handler`**，SIGBREAK 保持系统默认处置——进程被直接终止
  （退出码 `0xC000013A`），`finally` 一行都不执行，实测残留 2 个 `winword.exe`。故 `main()` 启动时
  把 SIGBREAK 也绑定到同一个处理器。

#### 4.3.1 并行（`--workers N`，ADR-008 / ADR-015）

- **分片派发**，不是「一文件一任务」：每任务都要新建 Word（1.5–3 s 冷启动），
  100 个文件切成 100 个任务等于把最贵的一步重复 100 次。轮询分配（`jobs[i::n]`）
  让大小文件在各片混排，避免「一片全是 22 页文档」。
- 结果经 `multiprocessing.Queue` 流式回流，父进程逐条打印。`join()` 只能拿最终列表，
  做不到「每完成一个立刻一行」，也保不住 worker 崩溃前已完成的结果。
- **单 worker 崩溃**：它上报过的结果保留，没上报的文件补一条 `worker_crashed` 失败。
  判据是「该分片里还有哪些 `src` 没出现过」，**不是**进程退出码——后者会把
  「已干净退出、只差最后一条消息」误判成崩溃。
- **加速比是次线性的**，必须如实承认：Word 的 PDF 导出存在全局争用，16 核机器上
  2 进程实测 1.28×（6 文件稳态 2.40 → 1.87 s/文件），100 份混合文件 247 s → 182 s（1.36×）。
  想要 4× 只有一个办法——换掉 Word 导出，那会牺牲保真度，不可接受。
  因此默认仍是 `--workers 1`；`--workers` 只在「文件多、单文件不大」时值得开。

### 4.4 退出码

| 码 | 含义 |
|---|---|
| 0 | 全部成功（含 skipped） |
| 1 | 部分失败 |
| 2 | 全部失败 / 参数错误 / 引擎不可用 |
| 130 | 用户中断 |

---

## 5. CLI 契约

```
docconv doctor                       # 探针：打印可用引擎、实际接管者、缺失字体、依赖版本
docconv to-pdf  <SRC...> [-o OUT] [--recursive] [--engine auto|word|wps] [--no-qc] [--workers N] [--dry-run]
docconv to-docx <SRC...> [-o OUT] [--recursive] [--engine pdf2docx|docling] [--no-qc] [--workers N] [--dry-run]
docconv batch   <SRC...> [-o OUT] [--recursive] [--flat] [--workers N] [--dry-run]
```

- `--engine auto`（默认）：按 ADR-002 探测链。
- `--engine word|wps`：强制指定，探测不到直接退出码 2 并说明原因。
- `--workers N`（默认 1）：`N=1` 为单进程复用实例串行；`N>1` 按 ADR-008 起 N 个 worker 进程，建议 2–4，超过 8 有 `warning` 提示。
- `--timeout N`（默认 120）：单文件超时秒数；超时即弃用当前实例并在下一个文件前重建（M1 已实现）。
- `--dry-run`：只打印将要处理的任务清单，不转换、不建输出目录。**打印的条数与真正执行后的
  报告条数一致**（跳过项也计入），否则「先看一眼」就没有意义。
- `batch` 的 `--engine-pdf` / `--engine-docx` 分别指定两条线的引擎，避免一个子命令里出现两个 `--engine`。
- 控制台输出用等宽表格，一行一个文件：`状态 | 文件 | 引擎 | 页数 | 表格 | 耗时 | 备注`。
  `--dry-run` 把状态列写成 `PLAN`；跳过项写 `SKIP` 并在备注里带「怎么办」。

---

## 6. 配置（`config.toml`）

```toml
[output]
dir = "out"                   # 相对路径按当前工作目录解析（绿色版 = 程序目录）
keep_structure = true         # false 等价于命令行 --flat
on_conflict = "suffix"        # suffix：追加 _1/_2；fail：重名记 skipped/name_conflict

[engine]
docx2pdf = "auto"             # auto | word | wps
pdf2docx = "pdf2docx"         # pdf2docx | docling
workers = 1                   # 1 = 单进程复用实例；>1 = 多进程，建议 2-4
timeout_s = 120               # 单文件超时，超时重建实例并记 convert 阶段失败
allow_virtual_printer = true  # **保留键**：ADR-011 的打印降级尚未实现，写进配置会告警并忽略

[qc]
enabled = true
text_min = 0.995
table_min = 0.95
pdf2docx_big_table_min = 0.90   # 大表（行数≥5）数量比；表格个数比只作报告诊断，不作门禁
pdf2docx_table_shape_min = 0.85

[fonts]
report_missing = true         # false = 连 FontNames 都不枚举（省掉每批 0.5 s 的往返）

[log]
level = "info"
```

CLI 参数覆盖 config，config 覆盖内置默认。**三层顺序固定，不得反过来。**

### 6.1 加载规则（读不到不算错，写错了才算）

1. `--config <path>` → 读它；**文件不存在直接报错**（退出码 2），不静默退回默认值。
2. 没给 `--config` → 读当前目录的 `config.toml`（绿色版的 `docconv.bat` 先 `cd /d "%~dp0"`，
   落点就是程序目录；GUI 与 CLI 用同一条规则）。文件不存在是正常的，全部走内置默认。
3. 未知键、非法取值、写在 `[section]` 之外的键、非法 TOML → 一律报错退出。
   拼错一个键却以为配置生效，比拒绝启动糟得多。
4. GUI 遇到配置错误**不阻塞启动**：退回内置默认值，把原因写进状态行与 tooltip、
   完整信息进 `gui.log`（pythonw 没有控制台，崩掉就只剩「双击没反应」）。

### 6.2 两项界面侧约定（配置里写了也不生效，属于 ADR-017 的产品决策）

- `[qc] enabled`：GUI 恒开质检（这个工具的价值就在数字上，不给人手滑关掉的机会）；
  CLI 仍然读它，`--no-qc` 也仍然有效。
- `[engine] workers`：GUI 按文件数与核数自动决定并行度，不读该键；CLI 读它。

---

## 7. 质检指标口径（必须照此实现，否则回归无法比较）

先做**文本规范化**：去掉所有空白（`\s+`→空）、统一换行、去掉零宽字符（`\u200b` 等）。**不做**全半角转换、不做简繁转换、不改数字格式——那会掩盖真实差异。

### 7.0 取文本的三个坑（实测踩过，必须先解决再算指标）

1. **目录域**。源 docx 里 TOC 是**域占位符**（内容可能是"（目录域：转换为 PDF 前应已更新）"），PDF 里却是**展开后的实际条目**。直接比对必然误判为大量差异。
   → 处理：源侧先 `Fields.Update()` 拿到展开结果，或把两侧的域内容都剔除后再比。一期的做法是**在文本比对前剔除目录段落**（源侧按 `fldSimple`/`fldChar` 识别，PDF 侧按目录页区域剔除）。
2. **页眉页脚**。PDF 每页重复出现，源 docx 只存于 header/footer part、不进正文流。实测同一文档：源全文 1,837 字符 vs 回转 2,908 字符，差额几乎全来自这两项。
   → 处理：两侧都剥离，规则见 §7.1 的"页眉页脚剥离"。
3. **表格内文字**。`python-docx` 的 `doc.paragraphs` **不包含表格单元格内的文字**，只遍历 paragraphs 会漏掉全部表格内容，指标虚高。
   → 处理：正文段落 + 所有 `table.rows[].cells[].text` 都要收集，单元格去重（合并单元格会让同一 `_tc` 在 `row.cells` 里重复出现）。
4. **字体名体系不同**。PDF 内是 PostScript 名（`SimSun`、`MicrosoftYaHei`、`STXihei`、`TimesNewRomanPSMT`、`ArialMT`），
   docx 内是声明名（宋体、微软雅黑、华文细黑、Times New Roman、Arial）。
   → 处理：任何字体比对先过 `PS_MAP` / `LATIN_PS_MAP` 映射（初版见 `probe_fonts.py`，M3 迁入 `util/fonts.py`）。
   不做映射就会把正常字体判成"丢失"，进而误报 `text_ratio` 退化。

### 7.1 DOCX→PDF

| 指标 | 计算 |
|---|---|
| `pages_src` | `app.ActiveDocument.Repaginate()` 后 `ComputeStatistics(2)`（wdStatisticPages） |
| `pages_pdf` | PyMuPDF `doc.page_count` |
| `pages_match` | 严格相等，布尔 |
| `text_ratio` | 源：python-docx 取所有段落 + 表格单元格文本 → 规范化；目标：PyMuPDF 逐页 `get_text("text")` → **剥离页眉页脚**（见下）→ 规范化；`difflib.SequenceMatcher(None, a, b).ratio()` |
| `table_count_src/pdf` | 源用 python-docx；目标用 PyMuPDF `page.find_tables()` |
| `table_shape_ratio` | 表格个数相同的前提下，逐表比较 `(rows, cols)` 完全一致的占比 |

**页眉页脚剥离**（否则每页重复的文字会把 ratio 拉低，误判失败）：
跨页出现次数 ≥ 页数 × 0.6 且位于每页顶部/底部 15% 区域内的文本行，判定为页眉页脚，从目标文本中剔除。

### 7.2 PDF→DOCX

| 指标 | 计算 |
|---|---|
| `text_ratio` | PyMuPDF `page.get_text("text")` vs python-docx 全文，同 §7.1 规范化 + SequenceMatcher |
| `table_count_src` | PyMuPDF `page.find_tables()` 的数量 |
| `table_count_ratio` | `min(src,dst)/max(src,dst)` |
| `table_shape_ratio` | 按出现顺序对齐后，`(rows, cols)` 一致的表占比 |
| `big_table_ratio` | 大表（行数 ≥5）数量比 `min(big_src,big_dst)/max(...)`，**这就是表结构门禁** |
| `images_src/dst` | PDF 图片数 vs DOCX 内联图片数，仅记录，不计入合格判定 |

**已知误差源，必须写进报告的 `warnings`**：
- 表格检测依赖线条（PyMuPDF `find_tables`，2026-12-17 前用 pdfplumber），**无框表检测不到** → `table_count_src` 可能偏低，指标失真。此类情况报告标注 `table_detect_unreliable`。
- 合并单元格在两边的表达方式不同（pdf 侧是网格空缺，docx 侧是 `gridSpan`/`vMerge`），比较 `(rows, cols)` 时以 docx 的实际网格为准。

**2026-12-09 实测校准，三条口径必须照此实现**：

1. **`text_ratio` 不能用 SequenceMatcher 单打独斗**。重建会把表格单元格里的文字**换顺序**
   （同一行里「阅读理解 / PPT 介绍 / 视频 / 现场指导」被重排），序列相似度因此跌到 0.76，
   但字符多重集比较显示**丢失 0 字符**。写法：

   ```
   lost_chars = sum((Counter(src_norm) - Counter(dst_norm)).values())   # 必须为 0
   seq_ratio  = SequenceMatcher(...).ratio()                            # 仅供参考
   ```
   合格判定看 `lost_chars == 0`，不看 `seq_ratio`。

2. **表个数天然不相等，不能当唯一判据**。22 页 FAT 附录 PDF 侧 59 张、回转 77 张，
   但源文档 22 张表**全部**能在回转结果里找到对应大表。差额全是「复选框框线」「带边框的
   标题段落」被识别成表——源 docx 用段落边框表达，PDF 里只是线框，pdf2docx 只能当表格。
   这是**结构等价、对象类型不同**，`table_count_ratio` 低不等于内容错。
   报告维度应是：`tables_dst` / `tables_src` / `big_tables_dst`（行数 ≥5）三者并列，
   由人判断碎片化程度。

   **因此表结构门禁用 `big_table_ratio`（大表数量比，阈值 `[qc] pdf2docx_big_table_min = 0.90`），
   不用 `table_count_ratio`**。个数比只作为报告里的诊断列；两侧个数不同时记一条
   `table_count_differs` 说明原因，但不判失败——碎片化主要产生单行伪表，
   把它当门槛会把「检测器碎片化」记成「内容缺失」。（2026-12-09 定口径，2026-12-16 代码才对齐，
   此前 `pdf2docx_table_count_min = 0.90` 一直是个假警报。）

3. **像素指标只作参考，不设阈值**。19 份真实表单闭环（WPS 版 PDF → 重建 → Word 导出）
   严格 IoU 0.20、±2px 0.70；而 DOCX→PDF 同引擎对照能到 1.0000。差距来自重建后表格位置
   约 10px 偏移与行高 ±2px 差异，1px 线宽错开即不重叠。**重建型转换不可能达到像素对齐**
   （ADR-004），把像素设成门槛会得出"全部不合格"的假结论。

**PDF→DOCX 的合格判据（按优先级）**：①`lost_chars == 0` ②表格形状与大表结构对得上
③页数与源 PDF 差值 ≤10% ④`warnings` 为空或已被解释。像素不入判据。

### 7.3 像素对比口径（2026-12-09 真实样本校准，**不许用严格 IoU**）

**结论先行：跨引擎像素对比必须用「容差匹配率」，严格 IoU 是一个会误导人的指标。**

19 份真实 GMP 表单（同一模板，Word 导出 vs 用户原有的 WPS 导出 PDF）实测：

| 指标 | 均值 | 最低 |
|---|---|---|
| 严格 IoU（`A∩B / A∪B`，二值化阈值 200） | **0.8544** | 0.8485 |
| 容差匹配率，允许 ±1px（对 B 做 1 次 3×3 膨胀后测 A 的覆盖率） | **0.9995** | 0.9993 |
| 容差匹配率，允许 ±2px | **1.0000** | 0.9999 |
| 反向（A 膨胀 2px 测 B 的覆盖率） | **1.0000** | 0.9999 |

严格 IoU 只有 0.85 的原因**不是内容差异**：1px 宽的表格线只要整体偏移 1px，重叠区就掉到近 0；字形抗锯齿边缘同理。±2px 时覆盖率到 1.0000，说明**不存在任何结构错位、内容缺失或错行**——差异全部落在亚像素位置与线宽上。

**实现要求**：
1. 二值化阈值固定 `gray < 200`，渲染固定 `DPI=200`（`fitz.csGRAY`），保证可比。
2. 报告里**同时输出严格 IoU 与 ±1px/±2px 容差匹配率**，不得只报一个。
3. 合格判定以**容差匹配率**为准，建议阈值 `pixel_match_2px ≥ 0.995`；严格 IoU 仅作趋势观察，**不设阈值**（设了必然全线红）。
4. 膨胀实现用 8 邻域迭代，不引 scipy——两行 numpy 即可，避免多一个依赖。

### 7.4 M3 实测补充（2026-12-09，覆盖 §7.0–§7.2 的实现细节）

以上口径在 M3 落地时撞到三处「照字面实现会算错」的地方，以下为最终实现约束，
实测数据见 `notes/m3-acceptance-2026-12-09.md`。

1. **合并单元格去重不许用 `id(cell._tc)`**。lxml 元素代理是临时对象，代理被回收后
   `id()` 会被下一个元素复用。实测 5×4 表只取到表头一行，源文本 1491→1092，
   `text_ratio` 假跌到 0.63。必须把**元素本身**放进 `set`（保持引用，identity 才稳定）。
2. **`cell.text` 不含嵌套表格，取文本必须递归**。`cell.text` 只拼 `cell.paragraphs`；
   pdf2docx 在复杂表单里会嵌表（FAT 附录顶层 `w:tbl` 22 个、XML 共 99 个），
   不递归会把整块文字算成丢失（实测虚报 330 字符）。取文本 = `cell.paragraphs` + 递归 `cell.tables`。
3. **页眉页脚重复判定前先把数字抹成 `#`**。页码逐页不同（`第1页共22页`/`第2页共22页`），
   按原文比永远到不了 60% 门槛，22 页文档的页脚全部漏剥（多 440 字符）。
   抹数字只用于**判定重复**，剔除仍要求本页该行位于顶部/底部 15% 区域内。

两条指标语义补充：

- **`table_shape_ratio` 与 `table_shape_gate`**：前者仅在**表格个数相等**时给数值，否则为 `null`；
  后者是门禁位，`true/false` 仅在同数时出现，异数时为 `null` 并另出 `table_count_differs`。
  理由：22 页 FAT 的 PDF 侧检出 59 张（源 22 张），按位置比形状必为 0，
  报 0 等于把「检测碎片化」冒充「内容错误」（§7.2 第 2 条同理）。
- **`text_ratio` 只用于 DOCX→PDF**。重建型天然 0.98 左右（单元格文字换序），
  拿它当门槛会得出「全部不合格」的假结论；PDF→DOCX 只认 `lost_chars == 0`。

**TOC 剔除只认「点线引导符 + 页码」形态**，不剔「目录」二字本身：源 docx 里它是普通段落，
PDF 侧剔掉会凭空制造 2 字符丢失（实测）。

---

## 8. 依赖与运行环境

`requirements.txt`（钉版本，不写 `>=`）：

```
pywin32==312
pdf2docx==0.5.13
PyMuPDF==1.27.2.3
python-docx==1.2.0
PySide6-Essentials==6.12.1   # M5 GUI：只装 Essentials，完整 PySide6 多带 250 MB 用不到的模块
# 可选：docling（另建 extra，不装进默认环境）
```

`requirements-dev.txt`：`pytest==9.2.0`、`ruff==0.17.7`、`Pillow==13.0.0`（截图探针/图标脚本用，不进交付目录）。
质检链路已只用 PyMuPDF（`find_tables` / `get_text`），**不再依赖 pdfplumber**（2026-12-17）。

（2026-12-09 实测安装版本：pywin32 312、pdf2docx 0.5.13、opencv-python-headless 5.1.0.95、numpy 2.5.5、Python 3.13.14）
（2026-12-10 M5 追加：PySide6_Essentials 6.12.1、shiboken6 6.12.1）

- **`PySide6-Essentials` 而非 `PySide6`**：前者只含 QtCore/QtGui/QtWidgets/QtNetwork 等基础模块，
  约 80 MB；后者额外带 WebEngine、3D、Charts、Multimedia，多约 250 MB，本工具一个都用不上（ADR-013 的体积约束）。

- 环境隔离：开发期用 `.venv`（Python 3.13），交付目录用 `runtime/python.exe`，**不依赖系统 PATH 里的 python**。
- 交付形态（ADR-013 + ADR-018）：官方 `python-3.13-embed-amd64` 的标准库 + `pip install --target lib`，
  目录可直接拷贝分发。CLI 冷启动实测 **0.183 s**（5 次中位）。GUI 首次显示 6.5–7.1 s（Qt 初始化 + 字体枚举，
  可用 `--native-python` 再省约 5 s）。**裁剪后目录 406.2 MB / 5226 文件**（未裁剪 564 MB）。
- 裁剪策略（`tools/build_dist.py prune`）：删 PySide6 未用的 Qt6 模块（Qml/Quick/Network/Sql/Multimedia…）、
  qml/translations 目录、cv2 视频编解码 DLL、pip/setuptools/wheel；**保留 qwindows 平台插件与 styles**。
  裁剪前后 doctor / 两侧转换 / GUI 截图一致。
- `pdf2docx` 会带入 `opencv-python-headless`、`numpy`，各依赖累计解压后约 130–160 MB，可接受。
- **打包形态禁止 `gencache.EnsureDispatch`**，统一 `Dispatch("{000209FF-...}")` late binding（ADR-013）。

---

## 9. 已知限制与风险（交付时必须告知）

1. **PDF→DOCX 的表格保真存在物理上限**。有线框 > 无框；单页表 > 跨页表；简单表头 > 复杂合并。`purpose.md` §6 的阈值（90%/85%）已经预留了容差。
   实测补充（2026-12-09）：①**表个数会多于源**——复选框框线、带边框段落被识别成表，22 页样本 59→77，属对象类型不同而非内容错。②**列宽会退化为等分**——列结构识别失败时（源 19×14 被识成 19×8），8 列全部等宽，单元格换行增多、行高被撑开。③**页数会涨**——22 页样本修正后 24 页（+9%），差额来自 ②。内容零丢失。
2. **Word 与 WPS 导出结果不完全一致**。同一 docx 两者页数可能差 1 页。因此 `engine_used` 必须可见，回归基准必须在**固定引擎**下建立。
3. **字体缺失会导致分页变化，且外观会变**。实测（`notes/fonts.md`）：缺失的中文字体被静默替换为 `SimSun`，
   `BitmapMissingFonts=True` **不生效**（PDF 内 Type3 数为 0）。因此字体缺失不是"外观无损的小瑕疵"，
   而是**字宽与字形都会变、分页可能随之改变**的真实风险。报告必须逐项列出 `missing_font`，源文档应在装有对应字体的机器上转换。
   补充：`FontNames` 中登记但实际未用上的字体（实测 `Minion Pro` → 落到 `Calibri`）记 `font_substituted`，不阻断转换。
4. **COM 进程退出有延迟，偶发残留**。实测（2026-12-09）：连续 3 次 `Quit()` 后，有 1 次在 0.5 s 内仍能观察到 `winword.exe`，随后自行退出。真正的卡死表现为长时间不退出。缓解：①批处理结束做进程差集清理（只杀本工具新增的 PID，绝不误杀用户已开的 Word）②单文件超时（默认 120 s）③超时或连续失败后重建实例。**M3 起不再调用 `Quit/CoUninitialize`**（RPC 0x800706be，见 §3.1），进程一律由差集清理结束。
5. **`--workers > 1` 的内存代价**。每个 worker 持有一个 Word 实例，约 300 MB 起，随文档复杂度上涨。8 GB 内存机器建议不超过 3。
6. **降级到虚拟打印机是有损的**。丢失书签/超链接/结构标签，且第三方虚拟打印机可能改变版心导致分页偏移。报告中必须出现 `degraded_virtual_printer` 警告，不得静默降级。
7. **加密 PDF / 权限受限 PDF 的处置不同**。需要打开密码 → `skipped`；仅禁打印/禁复制的权限限制 → 正常转换 + `pdf_permission_restricted` 警告。不做破解。判定必须用 `needs_pass` + 权限位，不能用 `is_encrypted`（ADR-006）。
8. **`.doc` 老格式不支持**，提示用户先在 Word 里另存为 `.docx`。
9. **WPS 降级达不到 G1 的 99.5% 文本一致率**。同一 docx 实测（2026-12-09）：Word 导出与 WPS 导出的 PDF 文本相似度 **0.9846**（差异主要是空白字符与字间距，无内容丢失），体积小约 38%，页数相同。因此 `engine_used = "wps"` 时报告必须标 `quality_degraded`，**不得声称满足 G1**。这是质量门禁，不是建议。
10. **GUI 没有 glass / 背景模糊效果**（ADR-016）。本机 DWM 接受材质 API 却不绘制，且 Qt 半透明窗口与系统材质原理互斥；「Qt 自绘半透明」只是无模糊的淡染色，会牺牲白底前的文字对比度，故按用户决定取消。现为**不透明深色面板 + 圆角 + 描边 + 柔和阴影**。与 macOS Liquid Glass 的观感差距是平台限制，不再追。
11. **GUI 最小分辨率与缩放要求**：内容区最小 900×600（逻辑像素），150% 缩放下初始窗口按 `availableGeometry()` 自适应，最小尺寸机器（1366×768）下会切到紧凑布局。低于此分辨率会出现横向滚动，不做支持承诺。
12. **GUI 关闭时会等后台线程收尾**，最长 8 s（`closeEvent` 里 `thread.wait(8000)`）。期间窗口已消失，属正常现象；强制结束进程可能残留 Word 实例，下次启动会由进程差集清理。
13. **绿色版目录较大（约 406 MB，5226 文件）**，因为随包分发 Python 运行时 + PySide6 + OpenCV/NumPy，
    以保证"解压即用、不依赖目标机环境"。这是 ADR-013 的 deliberate trade-off，不用单文件 exe 换取小体积。
14. **GUI 首次显示需 6–7 s**（其中 ~3.5 s 是 `GetDesktopWindow()` 首次调用的系统级窗口站初始化，
    非 Qt 问题；tkinter 与原生 Win32 同样要付，见 ADR-019 根因修订）。命令行子命令 0.2 s 出结果。
    用 `--native-python` 替换运行时 exe 可省约 5 s（ADR-018）；`session.py` 延迟导入再省 0.9 s（ADR-019）。
    都是构建期本地优化，不是运行期要求。换 GUI 框架/自写界面/常驻预热均无法消除这 3.5 s，已决定不改。
15. **`docconv.exe` 未签名**（ADR-019）。首次运行可能被 SmartScreen 提示"未知发布者"，此时可改用
    行为完全等价的 `docconv.bat`。签名需要代码签名证书，本项目不提供。

---

## 10. 变更纪律

- 新增/修改架构决策 → 先在 §1 增补 ADR，再改代码。
- 改指标口径 → 必须同步更新 `tests/golden/*/expected.json` 并在 `task.md` 记一条回归任务。
- 禁止在代码里出现未在 ADR 中说明的引擎切换逻辑。
- 提交前必须 `ruff check .` 与 `pytest` 全绿（测试在本地跑；CI 的 `package` job 只跑 `ruff check .` 当发版闸门）；
  版本号只改 `src/docconv/__init__.py`，`tools/*.rc` 与安装器的数字由 `tests/test_packaging.py` 校验。
- **`samples/` 下所有二进制必须由脚本生成、并登记在 `samples/README.md`**；
  `tests/test_samples_hygiene.py` 校验清单完整性、生成器可复现性，并扫描真实联系方式与单位名。
  这条规矩来自 2026-12-16 的事故：`samples/pdf_cases/加密_仅权限限制.pdf` 曾是一份真实客户
  表单的副本（公司名/联系人/电话/地址/身份证号/许可证号），随公开仓库分发了两个多月；
  事后清空该目录、改为脚本合成、重写历史并重建仓库。
