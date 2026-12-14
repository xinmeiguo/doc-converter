# M4 验收记录：批量与失败隔离

日期：2026-12-10 ｜ 语料：`<工作目录>/m4-corpus`（`tools/make_corpus.py` 可重建）
环境：Windows 11 26300 / Python 3.13.14 / Word 16.0（`Office16`）/ 16 逻辑核

---

## 一、出口条件

| 条件 | 实测 | 结论 |
|---|---|---|
| 100 份混合文件（80 docx + 15 pdf + 5 异常） | 100 份，见 §二 | 满足 |
| 一次跑完零崩溃 | 两次整批（单进程 / 2 进程）均正常返回，`pytest` 无 fatal 输出 | 满足 |
| 报告可完整复盘每个文件的结局 | `_report.json` 100 行，逐条有 status / reason / 阶段 | 满足 |
| 源目录哈希前后一致 | `make_corpus.py --verify`：**100 个文件，内容 / 大小 / mtime 全未变** | 满足 |

## 二、100 份混合语料的结局

语料构成（`tools/make_corpus.py`）：

- `docs/subA/notice_000..039.docx`、`docs/subB/notice_000..039.docx`（同名，用于造 `--flat` 冲突）
- `pdfs/notice_000..014.pdf`
- `bad/`：`01_broken.docx`（坏包）、`02_empty.docx`（0 字节）、`03_legacy.doc`（OLE 头）、
  `04_encrypted.pdf`（打开密码）、`05_scanned.pdf`（纯图片页）

结局分布（两轮一致）：

| 状态 | 数量 | 明细 |
|---|---|---|
| OK | 95 | 80 docx + 15 pdf |
| FAILED | 1 | `bad/01_broken.docx`：`open:com_error`「文件可能已经损坏」（外层 hresult `0x80020009` = `DISP_E_EXCEPTION`，内层 Word 码 `wdmain11.chm 25272`） |
| SKIPPED | 4 | `empty_file` / `legacy_doc` / `password_protected` / `no_text_layer` 各 1 |

退出码 **1**（部分失败，§4.4）。`--dry-run` 打印「共 100 个：可转换 98 / 跳过 2」，
与实际报告 100 行一致——展开阶段的 2 个跳过（0 字节、`.doc`）也要计入，
否则「先看一眼」会少算。

## 三、T4.1–T4.5 逐条

| 任务 | 实测 |
|---|---|
| T4.1 输入展开 | 递归忽略 `~$*`、`.venv`、隐藏文件、输出目录（按解析后绝对路径排除，不按名字——否则名叫 `out` 的输入目录会被整棵跳过）；`--dry-run` 100 = 实际 100 |
| T4.2 命名与相对结构 | `docs/subB/x.docx` → `OUT/docs/subB/x.pdf` 保持结构；`--flat` 下同名第二个落 `x_1.pdf` 且记 `name_collision`；源目录指纹不变 |
| T4.3 失败隔离与退出码 | 5 类异常件全部有状态与原因，整批不中断；0 / 1 / 2 三种退出码均有测试覆盖（`test_isolation.py`） |
| T4.4 `--workers N` | 100 份：**247 s（N=1）→ 176 s（N=2），1.40×**；worker 崩溃注入：丢失的只有它自己没上报的文件（`worker_crashed`），另一片全绿；收尾无残留 |
| T4.5 Ctrl+C | 真实 `CTRL_BREAK` 打断 12 份批处理：**退出码 130，残留 0**（中断前后各有 2 个 `winword.exe`，清完为 0） |

### 加速比的真实数字（不粉饰）

| 场景 | N=1 | N=2 | 加速 |
|---|---|---|---|
| 100 份混合（含 15 份 pdf） | 247 s | 176 s | **1.40×** |
| 40 份 docx（`docs/subA`） | ≈ 100 s（推算 2.5 s/份） | 74.7 s（1.87 s/份） | ≈ 1.34× |
| 6 份 docx 稳态（预热后） | 2.40 s/份 | 1.87 s/份 | 1.28× |

**次线性的原因**：Word 的 PDF 导出路径存在全局争用，两个实例同时导出时每份文件的
耗时从 2.4 s 涨到约 3.4 s，重叠率只有 1.3 左右。16 个逻辑核并未饱和，所以不是 CPU 限制。
要拿满 2×，唯一办法是换掉 Word 导出（牺牲保真度，ADR-012 已否决）。
故**默认仍 `--workers 1`**，`--workers` 只在「文件多、单份不大」时值得开。

### 单文件耗时构成（单页表单，COM 逐调用计时）

| 步骤 | 耗时 |
|---|---|
| `Documents.Open` | 0.50–0.82 s |
| `Fields.Update` / TOC 遍历 / `Repaginate` / `ComputeStatistics` | 各 0.02–0.06 s |
| `ExportAsFixedFormat` | **1.40 s** |
| `Close` | 0.10 s |
| 质检（`docx2pdf_metrics`） | 0.38 s |

结论：约 2.5 s/份是 Word 的地板，工具侧可优化的只有字体枚举（见 §四.1）。

## 四、这一轮抓到的四个真缺陷

### 1. 字体列表每个文件重算一遍（0.5 s/份）

`Application.FontNames` 有 **1532 项**，late binding 下每项一次跨进程调用，一次枚举 0.5 s。
81 份 docx 就是 40 s 的纯浪费——而字体列表在一次批处理期间不会变。
→ 按引擎身份（`kind|version|path`）在进程内缓存。多进程时每个 worker 各缓存一份。

### 2. Word 是自动化单实例，`--workers 2` 是假并行（最严重）

`win32com.client.dynamic.Dispatch(CLSID)` 会**附着到已经在跑的 Word**：连续两次调用
拿到同一个 PID（42184）。后果两层：

- 两个 worker 共用同一个 STA 实例，导出被 Word 内部串行化 → 10 份文件 31.3 s vs 串行 30.7 s；
- 任一 worker 收尾清理时杀掉另一个正在用的实例，对方拿到 `0x800706BE`。

→ 改用 `pythoncom.CoCreateInstance(CLSID, None, CLSCTX_LOCAL_SERVER, IID_IDispatch)`
+ `dynamic.Dispatch(oleobj)`（仍 late binding，不生成 gen_py）。实测三次调用三个不同 PID。
附带收益：不再共享用户的 Word 实例，「不误杀用户文档」从兜底策略变成结构保证。
记录见 design.md **ADR-015**。

### 3. PID 差集清理在多进程下互相误杀

每个会话原用「批处理开始后的 PID 差集」判定自己的进程。worker A 的基线里没有 worker B
稍后拉起的 Word，于是 A 收尾时把 B 的杀了 → B 后续导出报
`AttributeError: Open.ExportAsFixedFormat`（看着像导出模块的 bug，其实是被断了后路）。

→ 改为「**归属集合**」：会话在 `new_app` 前后各取一次快照，只记录**那一次**新增的 PID，
收尾只结束自己记下的。兜底清理再加一层「**只杀没有可见窗口的**」——automation 拉起的
Word 是隐藏的，用户双击打开的有窗口，宁可漏杀一个孤儿也不误杀用户未保存的文档。
记录见 design.md §3.1。

### 4. Word 会在批次中途自行退出，而调度层不知道

100 份并行跑三轮，其中两轮各出现 1–2 个 `0x800706BE` / `0x800706BA`：
上一次调用还成功，下一个 `Documents.Open` 就报「RPC 服务器不可用」。
这是 M3 已记录过的「automation 实例在关掉最后一个文档后会自行退出」，只是此前
单进程串行时它总发生在批处理末尾，看不出来。

→ 两层防护：
1. **每文件体检**：`app.Version` 一次往返（约 2 ms），探不到就提前重建实例，无痛；
2. **失联重试**：按 hresult 判断（`RPC_S_CALL_FAILED` / `RPC_S_SERVER_UNAVAILABLE` /
   `RPC_E_DISCONNECTED` 等）而不是按错误文本，重建实例后**重跑同一个文件**一次。
   坏文件在 `open` 阶段报的是「文件可能已经损坏」，hresult 不同，不会被误判成引擎问题。

修复后同一份语料复跑：`retried_after_engine_restart` 出现 0 次（体检已经拦住），
结局回到 95 / 1 / 4。

### 附带修掉的

- **`SIGBREAK` 没人处理**：CPython 只为 SIGINT 装了 `default_int_handler`，Ctrl+Break
  直接终止进程（退出码 `0xC000013A`），`finally` 一行不执行，实测残留 2 个 `winword.exe`。
  → `main()` 把 SIGBREAK 也绑到同一个处理器，worker 里把 multiprocessing 默认设置的
  `SIG_IGN` 改回来，中断时各处都能走清理路径。
- **`--dry-run` 与执行两套规划逻辑**：合并成 `_plan()` → `Plan`，dry-run 与执行共用同一份，
  条数不可能不一致。
- **同批重名互相覆盖**：规划阶段磁盘上还没有产物，只查磁盘会让 `a/x.docx` 与 `b/x.docx`
  在 `--flat` 下算到同一个路径 → 加内存占位集合 `taken`。
- **`print` 块缓冲**：重定向到日志文件时「一行一行出」不成立，加 `flush=True`。

## 五、已知限制

1. 加速比次线性（1.3–1.4×），原因见 §三，非实现缺陷。
2. `--recursive` 默认关闭，`batch` 对「所有文件都在子目录里」的目录必须先加 `--recursive`，
   否则报「没有找到可处理的文件」（退出码 2）。这是 §4.1 的既定语义，不是 bug。
3. `.doc` / `.rtf` / `.odt` 只跳过不转换：python-docx 读不了，质检链路整段缺失，
   「转出来但不敢担保」比「明确不转」更糟。
4. 扫描件不做 OCR，按 `no_text_layer` 跳过。
5. 源目录若出现 Office 锁文件（`~$xxx`），只在报告里记 `stray_lock_file`，**不替用户删**。
   正常路径实测不产生（单进程/2 进程各 6 份，源目录零新增）；只有被强杀的实例可能留下。

## 六、复现命令

```bash
python tools/make_corpus.py --out <工作目录>/m4-corpus      # 建 100 份语料 + 指纹清单
docconv batch <工作目录>/m4-corpus --recursive -o out/a --workers 1
docconv batch <工作目录>/m4-corpus --recursive -o out/b --workers 2
python tools/make_corpus.py --out <工作目录>/m4-corpus --verify   # 源目录指纹复核
pytest tests -q                                                  # 59 passed
```
