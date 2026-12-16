"""T0.4 探针：WPS 独立 ProgID (KWps.Application) 能否实例化并导出。

安全约束：用户当前有多个 wps.exe 在跑，可能正在编辑文档。
先判断这次 Dispatch 是否新建了实例（PID 差集非空）：
- 新建 → 是我们自己的实例，可以安全导出并 Quit
- 未新建 → 连到了用户正在用的实例，只读属性，不导出、不 Quit
"""

from __future__ import annotations

import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "src"))

import fitz
import pythoncom
import win32com.client.dynamic

from docconv.engines.com_word import WPS_PROGID, identify

SRC = ROOT / "samples" / "sample_basic.docx"
OUT = ROOT / "samples" / "sample_basic_wps.pdf"


def procs(name: str) -> set[int]:
    try:
        out = subprocess.run(
            ["tasklist", "/FI", f"IMAGENAME eq {name}", "/FO", "CSV", "/NH"],
            capture_output=True, text=True, errors="ignore", timeout=15,
        ).stdout
    except Exception:  # noqa: BLE001
        return set()
    pids: set[int] = set()
    for line in out.splitlines():
        parts = line.split('","')
        if len(parts) >= 2 and parts[1].strip('"').isdigit():
            pids.add(int(parts[1].strip('"')))
    return pids


def main() -> int:
    pythoncom.CoInitialize()
    before = procs("wps.exe")
    print(f"基线 wps PID: {sorted(before)}")

    app = None
    try:
        app = win32com.client.dynamic.Dispatch(WPS_PROGID)
        info = identify(app)
        time.sleep(1.0)
        new = procs("wps.exe") - before
        print(f"identify -> kind={info.kind} v={info.version} build={info.build}")
        print(f"path     = {info.path}")
        print(f"新增 wps PID: {sorted(new)}")

        if not new:
            print("⚠ 判定：连到了已存在的实例（可能是用户正在用的），跳过导出与 Quit。")
            return 0

        app.Visible = False
        app.DisplayAlerts = 0
        doc = app.Documents.Open(
            FileName=str(SRC), ConfirmConversions=False,
            ReadOnly=True, AddToRecentFiles=False, Visible=False,
        )
        try:
            doc.Fields.Update()
            if OUT.exists():
                OUT.unlink()
            doc.ExportAsFixedFormat(str(OUT), 17)   # WPS 精简参数（ADR-011 备注）
            print("WPS ExportAsFixedFormat(2 参数): OK")
        finally:
            doc.Close(SaveChanges=False)
    except Exception as exc:  # noqa: BLE001
        print(f"FAILED: {type(exc).__name__}: {exc}")
        return 1
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception as exc:  # noqa: BLE001
                print(f"Quit 警告: {exc}")
        pythoncom.CoUninitialize()

    time.sleep(0.5)
    if OUT.exists():
        d = fitz.open(OUT)
        text_len = len("".join(p.get_text() for p in d))
        print(f"PDF 页数={d.page_count} 体积={OUT.stat().st_size} 文本长度={text_len}")
        d.close()
    else:
        print("PDF 未生成")
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
