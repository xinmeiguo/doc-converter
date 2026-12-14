"""T0.2 探针：验证 CLSID 直连拿到的到底是谁。

对照 design.md ADR-002 / §0：
- 按 CLSID {000209FF-...} 实例化 → 期望 kind=word，Path 指向 Microsoft Office
- 按 ProgID "Word.Application" 实例化 → 期望 kind=wps（被 HKCU 覆盖）
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))

import pythoncom
import win32com.client.dynamic

from docconv.engines.com_word import WORD_CLSID, identify


def probe(label: str, factory) -> dict:
    pythoncom.CoInitialize()
    app = None
    try:
        app = factory()
        info = identify(app)
        print(f"[{label}] identify -> {info.kind}")
        print(f"[{label}] version   = {info.version}")
        print(f"[{label}] build     = {info.build}")
        print(f"[{label}] path      = {info.path}")
        print(f"[{label}] usable    = {info.usable}")
        return {"kind": info.kind, "path": info.path}
    except Exception as exc:  # noqa: BLE001
        print(f"[{label}] FAILED: {type(exc).__name__}: {exc}")
        return {"kind": "error", "path": str(exc)}
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception as exc:  # noqa: BLE001
                print(f"[{label}] Quit warning: {exc}")
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    print("=" * 60)
    r1 = probe("CLSID", lambda: win32com.client.dynamic.Dispatch(WORD_CLSID))
    print("=" * 60)
    r2 = probe("ProgID", lambda: win32com.client.dynamic.Dispatch("Word.Application"))
    print("=" * 60)
    print(f"结论：CLSID -> {r1['kind']}  |  ProgID -> {r2['kind']}")
