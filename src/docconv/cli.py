"""命令行入口（design.md §5）。

四个子命令：`doctor` / `to-pdf` / `to-docx` / `batch`。
三者共用一套「先规划、再执行」的流程（`_plan` → `_execute`），
这样 `--dry-run` 打印的清单与真正跑起来的任务**必然**是同一份，不会两处算两遍。
"""

from __future__ import annotations

import argparse
import logging
import signal
import sys
import time
import unicodedata
from importlib import metadata
from pathlib import Path

from .config import Config
from .engines import com_word
from .models import JobResult, Status
from .session import Plan, build_plan, execute, finalize
from .util import paths as upaths

log = logging.getLogger("docconv")

# 旧名保留：测试与脚本按 `cli._plan` 调用。规划逻辑只存在于 session.py 一处。
_plan = build_plan

EXIT_OK = 0
EXIT_PARTIAL = 1
EXIT_FATAL = 2
EXIT_INTERRUPT = 130


# ---------------------------------------------------------------- 控制台输出
def _w(text: str) -> int:
    """显示宽度：CJK 全角算 2 列，否则表格在中文文件名上必然错位。"""
    return sum(2 if unicodedata.east_asian_width(c) in ("W", "F") else 1 for c in text)


def _pad(text: str, width: int) -> str:
    return text + " " * max(0, width - _w(text))


def print_table(headers: list[str], rows: list[list[str]]) -> None:
    """定宽表格（M3 报告与测试输出用；CLI 主流程走流式 COLS 版）。"""
    widths = [max(_w(h), *(_w(r[i]) for r in rows)) if rows else _w(h) for i, h in enumerate(headers)]
    print("  ".join(_pad(h, w) for h, w in zip(headers, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(_pad(c, w) for c, w in zip(r, widths)))

# 流式输出要求「每完成一个立即一行」，无法先扫一遍算宽度，故用固定列宽（超宽截断）。
COLS = [("状态", 5), ("文件", 40), ("引擎", 8), ("页数", 10), ("表格", 9), ("耗时", 7), ("备注", 52)]


def print_header() -> None:
    print("  ".join(_pad(h, w) for h, w in COLS))
    print("  ".join("-" * w for _, w in COLS))


def _clip(text: str, width: int) -> str:
    if _w(text) <= width:
        return text
    out, used = "", 0
    for ch in text:
        cw = 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
        if used + cw > width - 1:
            return out + "…"
        out += ch
        used += cw
    return out


def _row(result: JobResult, status_text: str | None = None) -> list[str]:
    m = result.metrics
    pages = "-"
    if "pages_pdf" in m:
        pages = str(m["pages_pdf"])
        if "pages_src" in m:
            pages = f"{m['pages_pdf']}/{m['pages_src']}"
            if m.get("pages_match") is False:
                pages += " !"
    tables = "-"
    if "tables_dst" in m:  # PDF→DOCX
        tables = f"{m.get('tables_src', '-')}/{m['tables_dst']}"
        if m.get("table_shape_gate") is False:
            tables += " !"
    elif "table_count_pdf" in m:  # DOCX→PDF
        tables = f"{m.get('table_count_src', '-')}/{m['table_count_pdf']}"
        if m.get("table_shape_gate") is False:
            tables += " !"
    status = status_text or {"ok": "OK", "failed": "FAIL", "skipped": "SKIP"}.get(
        str(result.status), str(result.status)
    )
    note = ""
    if result.error_stage:
        note = f"{result.error_stage}:{result.error_type}"
        if result.error_message:
            note += f" {result.error_message[:40]}"
    elif result.reason:
        note = result.reason
        if result.error_message:  # 跳过项把提示放在这里（"请另存为 .docx" 之类）
            note += f"：{result.error_message}"
    elif result.warnings:
        note = "; ".join(result.warnings)
    duration = "-" if status_text else f"{result.duration_s:.1f}s"
    return [
        status,
        _clip(result.job.display, COLS[1][1]),
        result.engine_used or "-",
        pages,
        tables,
        duration,
        _clip(note, COLS[-1][1]),
    ]


def print_row(result: JobResult, status_text: str | None = None) -> None:
    # flush=True：重定向到日志文件时 stdout 是块缓冲的，不刷就一直看不到进度，
    # 「一行一行出」的承诺只在终端里成立。批量跑半小时时这一点很要命。
    print("  ".join(_pad(c, w) for c, (_, w) in zip(_row(result, status_text), COLS)), flush=True)


# ---------------------------------------------------------------- doctor
def _dep_version(dist: str) -> str:
    try:
        return metadata.version(dist)
    except metadata.PackageNotFoundError:
        return "未安装"


def _wps_registered() -> bool:
    import winreg

    for root in (winreg.HKEY_CLASSES_ROOT,):
        try:
            winreg.CloseKey(winreg.OpenKey(root, "KWps.Application"))
            return True
        except OSError:
            continue
    return False


COMMON_FONTS = ["宋体", "黑体", "微软雅黑", "仿宋", "楷体", "Times New Roman", "Arial"]


def cmd_doctor(_args: argparse.Namespace) -> int:
    from .util import fonts

    print("docconv doctor —— 环境探针\n")
    print(f"Python      {sys.version.split()[0]}  ({sys.executable})")
    deps = {d: _dep_version(d) for d in ("pywin32", "pdf2docx", "PyMuPDF", "pdfplumber", "python-docx")}
    print("依赖        " + " / ".join(f"{k} {v}" for k, v in deps.items()))
    print(f"WPS ProgID  KWps.Application {'已注册' if _wps_registered() else '未注册（无降级引擎）'}")

    try:
        with com_word.word_app("auto") as (app, info):
            print(f"CLSID 直连  {info.kind} v{info.version} build {info.build}")
            print(f"            引擎路径 {info.path}")
            if info.kind != "word":
                print("            警告：未拿到 Microsoft Word，导出结果可能与手动另存不一致")
            try:
                names = fonts.word_font_names(app)
                print(f"字体        Word 可用 {len(names)} 项")
                lower = {n.lower() for n in names}
                # 用 √/× 而不是 ✓/✗：后两者在 GBK(936) 代码页里编码不了，
                # 打包后在 cmd 里会整个抛 UnicodeEncodeError（详见 _relax_console_encoding）。
                marks = " ".join(f"{n}{'√' if n.lower() in lower else '×'}" for n in COMMON_FONTS)
                print(f"            常用：{marks}")
            except Exception as exc:  # noqa: BLE001
                print(f"字体        枚举失败：{exc}")
            # 目录域可用性只在真 Word 上有意义，这里只报版本，不尝试更新
    except com_word.EngineError as exc:
        print(f"CLSID 直连  失败：{exc}")
        print("            结论：DOCX→PDF 不可用（本机无可用 Word/WPS 自动化引擎）")
        return EXIT_FATAL

    print("\n结论        DOCX→PDF 可用；PDF→DOCX 走 pdf2docx（不依赖 Office）")
    return EXIT_OK


# ---------------------------------------------------------------- 规划
# 展开、命名、跳过原因全部在 `session.build_plan`（本文件顶部以 `_plan` 别名引用）。
# 这里是命令行的入口：只负责参数 → Config → Plan 的转接，不再自己实现一遍。


# ---------------------------------------------------------------- 执行
def _execute(plan: Plan, cfg: Config, t0: float) -> int:
    """跑完整个计划：跳过项立刻出结论，转换项按类型分组交给调度层。"""
    print_header()
    for r in plan.skipped:
        print_row(r)

    results = execute(plan, cfg, on_result=print_row)
    return _finish(plan, results, cfg, t0)


def _finish(plan: Plan, results: list[JobResult], cfg: Config, t0: float) -> int:
    """收尾：写报告 + 汇总 + 退出码。四个命令共用，避免多份漂移。"""
    # 报告（purpose.md G4：每次执行产出质检报告）。口径只在 qc.report 里实现一次。
    json_path, csv_path, summary = finalize(plan, results, cfg)

    engines = sorted({r.engine_used for r in results if r.engine_used})
    print(
        f"\n完成 {summary['total']} 个：成功 {summary['ok']} / 失败 {summary['failed']} / "
        f"跳过 {summary['skipped']}，总耗时 {time.perf_counter() - t0:.1f}s，"
        f"引擎 {'+'.join(engines) or '-'}"
    )

    skipped_rows = [r for r in results if r.status is Status.SKIPPED]
    if skipped_rows:
        reasons: dict[str, int] = {}
        for r in skipped_rows:
            reasons[r.reason or "unknown"] = reasons.get(r.reason or "unknown", 0) + 1
        detail = "、".join(f"{k}×{v}" for k, v in sorted(reasons.items()))
        print(f"跳过原因：{detail}")

    # 质检退化项：只打印非零项，避免「全部合格」也刷屏
    if summary["pages_mismatch"]:
        names = "、".join(r.job.display for r in results if r.metrics.get("pages_match") is False)
        print(f"页数不一致 {summary['pages_mismatch']} 个：{names}")
    if summary["text_loss"]:
        names = "、".join(
            f"{r.job.display}(-{r.metrics.get('lost_chars')}字)"
            for r in results
            if (r.metrics.get("lost_chars") or 0) > 0
        )
        print(f"字符丢失 {summary['text_loss']} 个：{names}")
    if summary["table_shape_mismatch"]:
        names = "、".join(
            r.job.display for r in results if r.metrics.get("table_shape_gate") is False
        )
        print(f"表格形状不一致 {summary['table_shape_mismatch']} 个（详见报告 metrics）：{names}")
        if cfg.engine_pdf2docx == "pdf2docx":
            print("可试 --engine docling（ADR-005：不自动切换，避免耗时不可控）")
    print(f"报告：{json_path.resolve()}")
    print(f"      {csv_path.resolve()}")

    if summary["failed"] == 0:
        return EXIT_OK
    return EXIT_FATAL if summary["ok"] == 0 else EXIT_PARTIAL


def _dry_run(plan: Plan) -> int:
    """只打印计划，不建目录、不碰文件、不转换。

    打印的条数与真正执行时的报告条数必须一致——否则「先看一眼」就没有意义了。
    """
    print_header()
    for r in plan.skipped:
        print_row(r)
    for job in plan.jobs:
        print_row(JobResult(job=job, status=Status.OK), status_text="PLAN")
    print(
        f"\n共 {plan.total} 个：可转换 {len(plan.jobs)} / 跳过 {len(plan.skipped)}"
        f"（--dry-run 未执行任何转换）"
    )
    return EXIT_OK


def _apply_cli_overrides(cfg: Config, args: argparse.Namespace) -> None:
    if getattr(args, "out", None):
        cfg.out_dir = Path(args.out)
    if getattr(args, "flat", False):
        cfg.flat = True
    if getattr(args, "no_qc", False):
        cfg.qc_enabled = False
    if getattr(args, "timeout", None):
        cfg.timeout_s = float(args.timeout)
    # 引擎：to-pdf / to-docx 用 --engine，batch 用 --engine-pdf / --engine-docx
    if getattr(args, "engine", None):
        if args.cmd == "to-pdf":
            cfg.engine_docx2pdf = args.engine
        else:
            cfg.engine_pdf2docx = args.engine
    if getattr(args, "engine_pdf", None):
        cfg.engine_docx2pdf = args.engine_pdf
    if getattr(args, "engine_docx", None):
        cfg.engine_pdf2docx = args.engine_docx
    if getattr(args, "workers", None):
        cfg.workers = max(1, int(args.workers))
        if cfg.workers > 8:
            print(f"提示：--workers {cfg.workers} 会起同样多的 Word 实例，建议不超过 4。")


def _run_cmd(args: argparse.Namespace, *, docx: bool, pdf: bool) -> int:
    cfg = Config.load(Path(args.config) if args.config else None)
    _apply_cli_overrides(cfg, args)

    plan = _plan(
        [Path(s) for s in args.src], cfg, docx=docx, pdf=pdf, recursive=bool(args.recursive)
    )
    if plan.total == 0:
        wanted: set[str] = set()
        if docx:
            wanted |= upaths.DOCX_SUFFIXES
        if pdf:
            wanted |= upaths.PDF_SUFFIXES
        print(f"没有找到可处理的 {'/'.join(sorted(wanted))} 文件。", file=sys.stderr)
        return EXIT_FATAL
    if args.dry_run:
        return _dry_run(plan)

    cfg.out_dir.mkdir(parents=True, exist_ok=True)
    mode = "单进程串行" if cfg.workers == 1 else f"{cfg.workers} 进程并行"
    print(f"待处理 {plan.total} 个（可转换 {len(plan.jobs)}），{mode}，输出到 {cfg.out_dir.resolve()}\n")
    return _execute(plan, cfg, time.perf_counter())


def cmd_to_pdf(args: argparse.Namespace) -> int:
    return _run_cmd(args, docx=True, pdf=False)


def cmd_to_docx(args: argparse.Namespace) -> int:
    return _run_cmd(args, docx=False, pdf=True)


def cmd_batch(args: argparse.Namespace) -> int:
    """按扩展名自动分派：`.docx` → PDF，`.pdf` → DOCX，一次跑完混合目录。"""
    return _run_cmd(args, docx=True, pdf=True)


# ---------------------------------------------------------------- 参数
def _add_common(sp: argparse.ArgumentParser, *, workers_hint: str) -> None:
    sp.add_argument("src", nargs="+", help="文件或目录（可多个）")
    sp.add_argument("--config", help="配置文件路径（默认 ./config.toml）")
    sp.add_argument("-o", "--out", help="输出目录（默认 ./out）")
    sp.add_argument("--workers", type=int, help=workers_hint)
    sp.add_argument("--no-qc", action="store_true", help="跳过质检指标（明显更快，少了质量门禁）")
    sp.add_argument("--flat", action="store_true", help="输出展平，不保持目录结构")
    sp.add_argument("--recursive", action="store_true", help="递归扫描子目录")
    sp.add_argument("--dry-run", action="store_true", help="只打印将要处理的清单，不转换")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="docconv", description="本地批量文档转换（格式保真优先）")
    p.add_argument("-v", "--verbose", action="store_true", help="输出调试日志")
    p.add_argument("--config", help="配置文件路径（默认 ./config.toml）")
    sub = p.add_subparsers(dest="cmd", required=True)

    sub.add_parser("doctor", help="探针：可用引擎、实际接管者、依赖与字体")

    sp = sub.add_parser("to-pdf", help="DOCX → PDF")
    _add_common(sp, workers_hint="并行进程数（默认 1；建议 2–4）")
    sp.add_argument("--engine", choices=["auto", "word", "wps"], help="强制指定引擎")
    sp.add_argument("--timeout", type=float, help="单文件超时秒数（默认 120）")

    dp = sub.add_parser("to-docx", help="PDF → DOCX（重建版面，重点保表格）")
    _add_common(dp, workers_hint="并行进程数（默认 1；建议 2–4）")
    dp.add_argument("--engine", choices=["pdf2docx", "docling"], help="重建引擎")

    bp = sub.add_parser("batch", help="混合目录：.docx→PDF，.pdf→DOCX，一次跑完")
    _add_common(bp, workers_hint="并行进程数（默认 1；建议 2–4）")
    bp.add_argument("--engine-pdf", help="DOCX→PDF 引擎（auto|word|wps）")
    bp.add_argument("--engine-docx", help="PDF→DOCX 引擎（pdf2docx|docling）")
    return p


def _install_ctrl_break() -> None:
    """把 Ctrl+Break 也变成 KeyboardInterrupt。

    CPython 只为 SIGINT（Ctrl+C）装了 `default_int_handler`，SIGBREAK（Ctrl+Break）
    保持系统默认处置——进程被直接终止，退出码 0xC000013A，`finally` 一行都不执行。
    于是引擎与 Word 进程全部变成孤儿（实测：中断后残留 2 个 winword.exe）。
    装上同一个处理器，两条中断路径就都走 `except KeyboardInterrupt` 的清理。
    """
    if not hasattr(signal, "SIGBREAK"):
        return
    try:
        signal.signal(signal.SIGBREAK, signal.default_int_handler)
    except (ValueError, OSError):  # 非主线程 / 无控制台（如被 GUI 嵌入）
        log.debug("SIGBREAK 处理器安装失败，已忽略")


def _relax_console_encoding() -> None:
    """让输出永不因为编码而崩。

    打包成绿色版后，`python.exe` 继承的是 cmd 的代码页（中文系统为 936/GBK）。
    只要打印一个 GBK 编不了的字符（`✓`、emoji、部分日文假名、生僻字文件名），
    `print` 就抛 `UnicodeEncodeError`，**把整段诊断/报告打断**——诊断工具自己
    崩在诊断上是最坏的结果。

    这里只放宽错误处理而不改编码：控制台是 GBK 就继续用 GBK，编不了的字符降级成
    `?`；bat 启动时已 `chcp 65001`，所以正常情况仍是完整的 UTF-8 显示。
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")  # type: ignore[union-attr]
        except (AttributeError, ValueError):  # 非 TextIOWrapper（被重定向/嵌入）时跳过
            pass


def main(argv: list[str] | None = None) -> int:
    _relax_console_encoding()
    args = build_parser().parse_args(argv)
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s %(name)s: %(message)s",
    )
    _install_ctrl_break()
    try:
        if args.cmd == "doctor":
            return cmd_doctor(args)
        if args.cmd == "to-pdf":
            return cmd_to_pdf(args)
        if args.cmd == "to-docx":
            return cmd_to_docx(args)
        if args.cmd == "batch":
            return cmd_batch(args)
        print(f"未实现的子命令：{args.cmd}", file=sys.stderr)
        return EXIT_FATAL
    except KeyboardInterrupt:
        print("\n已中断（引擎与 COM 进程已清理）。", file=sys.stderr)
        return EXIT_INTERRUPT
    except (com_word.EngineError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return EXIT_FATAL


if __name__ == "__main__":
    raise SystemExit(main())
