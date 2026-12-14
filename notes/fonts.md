# 本机字体可用性（T0.7 实测 2026-12-09）

- 引擎：word v16.0（`C:\Program Files\Microsoft Office\Root\Office16`）
- 样本：`samples/font_probe.docx`（16 种字体，西文统一 Times New Roman，中文走 eastAsia）
- 产物：`samples/font_probe.pdf`
- Word `FontNames` 总数：1532

| 字体 | 预期 | Word 判定 | PDF 实际字体 | 结论 |
|---|---|---|---|---|
| 宋体 | 已装 | installed | Cambria, SimSun, TimesNewRomanPSMT | 正常 |
| 黑体 | 已装 | installed | Cambria, SimHei, TimesNewRomanPSMT | 正常 |
| 微软雅黑 | 已装 | installed | Cambria, MicrosoftYaHei, TimesNewRomanPSMT | 正常 |
| 仿宋 | 已装 | installed | Cambria, FangSong, TimesNewRomanPSMT | 正常 |
| 楷体 | 已装 | installed | Cambria, KaiTi, TimesNewRomanPSMT | 正常 |
| Times New Roman | 已装 | installed | Cambria, SimSun, TimesNewRomanPSMT | 正常 |
| Arial | 已装 | installed | ArialMT, Cambria, SimSun | 正常 |
| Segoe UI | 已装 | installed | Cambria, SegoeUI, SimSun | 正常 |
| Cambria | 已装 | installed | Cambria, SimSun | 正常 |
| 华文细黑 | 未装 | installed | Cambria, STXihei, TimesNewRomanPSMT | 正常 |
| Minion Pro | 未装 | installed | Calibri, SimSun | 标称已装但实际落 ['Calibri', 'SimSun'] |
| 方正小标宋简体 | 未装 | MISSING | Cambria, SimSun, TimesNewRomanPSMT | 缺失 → 替换为 ['Cambria', 'SimSun', 'TimesNewRomanPSMT'] |
| 方正仿宋_GBK | 未装 | MISSING | Cambria, SimSun, TimesNewRomanPSMT | 缺失 → 替换为 ['Cambria', 'SimSun', 'TimesNewRomanPSMT'] |
| 汉仪中黑简 | 未装 | MISSING | Cambria, SimSun, TimesNewRomanPSMT | 缺失 → 替换为 ['Cambria', 'SimSun', 'TimesNewRomanPSMT'] |
| 思源宋体 | 未装 | MISSING | Cambria, SimSun, TimesNewRomanPSMT | 缺失 → 替换为 ['Cambria', 'SimSun', 'TimesNewRomanPSMT'] |
| Garamond | 未装 | installed | Cambria, Garamond, SimSun | 正常 |

**缺失清单（4 个）**：方正小标宋简体、方正仿宋_GBK、汉仪中黑简、思源宋体

**Type3 栅格化**：**无**（`BitmapMissingFonts=True` 未产生位图字体）

## 关键结论

1. **缺失字体走的是「静默替换」，不是 ADR-010 假设的「栅格化」。** 缺失的四个字体全部落到 `SimSun`（宋体），PDF 内无任何 Type3 字体。因此 `BitmapMissingFonts=True` 在本机 Office 16 上对中文缺失字体**不生效**——外观会变（字宽、字形都不同），且**不会**因为栅格化而保持外观。
2. 由此推论：**缺失字体检测从「可选提示」升级为「必须项」**。检测判据只能用 `Application.FontNames`（PDF 侧无法回溯原始声明字体，只能看到替换后的结果）。
3. 字体名在 PDF 中一律是 **PostScript 名**，与 docx 中的声明名不同（宋体→`SimSun`、微软雅黑→`MicrosoftYaHei`、华文细黑→`STXihei`、Times New Roman→`TimesNewRomanPSMT`、Arial→`ArialMT`）。任何「按字体名比对」的质检逻辑都必须先建双向映射表，否则会把正常字体误判为缺失。映射表初版见 `probe_fonts.py` 的 `PS_MAP` / `LATIN_PS_MAP`，M3 迁入 `util/fonts.py`。
4. `华文细黑` 在本机**确实已装**（随 Office 附带），此前「未装」的预期是错的。
5. **`FontNames` 里存在 ≠ 排版时用得上**。`Minion Pro` 出现在 `FontNames` 中，但该段落的西文实际落到了 `Calibri`——说明字体名登记与实际可用字形不是一回事。因此缺失字体检测**以 FontNames 判定为主、以 PDF 实际落点为佐证**，不能只看前者，也不能只看后者。

## 口径说明

- Word 判定：`Application.FontNames` 全量集合，大小写不敏感比对。
- PDF 实际字体：PyMuPDF `page.get_text("dict")` 逐 span 读取，去子集前缀（`ABCDEF+`）。
- Type3 = `BitmapMissingFonts=True` 下缺失字体被转成位图的证据，本次**未出现**。
