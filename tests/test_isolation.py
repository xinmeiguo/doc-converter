"""失败隔离与退出码（T4.3）。

判据只有两条，但两条都不能少：
  1. **每个文件都有结局** —— 报告里查得到的 src 数 = 输入文件数；
  2. **进程不中断** —— 坏文件不能把整批带下水。

退出码按 §4.4：全成功 0 / 部分失败 1 / 全失败或参数错 2 / 中断 130。
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path

import fitz

from conftest import SAMPLES
from docconv import cli

# 合成样本：客户 PDF 不入库，这里只需要「一份能用的 PDF」
PDF_SEED = SAMPLES / "sample_basic.pdf"


def _encrypted(dst: Path) -> None:
    doc = fitz.open(str(PDF_SEED))
    try:
        doc.save(str(dst), encryption=fitz.PDF_ENCRYPT_AES_256, owner_pw="o", user_pw="secret")
    finally:
        doc.close()


def _scanned(dst: Path) -> None:
    """纯图片页：没有文字层，probe 应判 no_text_layer。"""
    doc = fitz.open()
    try:
        page = doc.new_page(width=595, height=842)
        pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 16, 16), 0)
        pix.clear_with(230)
        page.insert_image(page.rect, pixmap=pix)
        doc.save(str(dst))
    finally:
        doc.close()


def _build_mixed(root: Path) -> list[Path]:
    good = root / "good.pdf"
    shutil.copyfile(PDF_SEED, good)

    _encrypted(root / "enc.pdf")
    _scanned(root / "scan.pdf")
    (root / "empty.docx").write_bytes(b"")
    (root / "legacy.doc").write_bytes(bytes.fromhex("d0cf11e0a1b11ae1") + b"\x00" * 64)
    (root / "broken.docx").write_bytes(b"not a zip at all")  # 坏包：open 阶段必失败
    return sorted(p for p in root.iterdir() if p.is_file())


def test_every_input_has_an_outcome(tmp_path: Path) -> None:
    src = tmp_path / "in"
    src.mkdir()
    inputs = _build_mixed(src)
    out = tmp_path / "out"

    code = cli.main(
        ["batch", str(src), "-o", str(out), "--recursive", "--no-qc", "--workers", "1"]
    )
    assert code in (cli.EXIT_OK, cli.EXIT_PARTIAL, cli.EXIT_FATAL), "进程必须正常返回，不是崩溃"

    report = json.loads((out / "_report.json").read_text(encoding="utf-8"))
    rows = report["results"]
    assert len(rows) == len(inputs), "每个输入文件都必须有一条结局"

    by_name = {Path(r["job"]["src"]).name: r for r in rows}
    assert set(by_name) == {p.name for p in inputs}

    assert by_name["enc.pdf"]["status"] == "skipped"
    assert by_name["enc.pdf"]["reason"] == "password_protected"
    assert by_name["scan.pdf"]["reason"] == "no_text_layer"
    assert by_name["empty.docx"]["reason"] == "empty_file"
    assert by_name["legacy.doc"]["reason"] == "legacy_doc"
    assert by_name["good.pdf"]["status"] == "ok", by_name["good.pdf"].get("error_message")

    # 坏 docx：有引擎时是 open 失败；无引擎时是 engine_unavailable。两种都不能是 ok。
    assert by_name["broken.docx"]["status"] != "ok"

    # 既不是全成功（有坏件）也不是全失败（good.pdf 成了），按 §4.4 只能是 1
    assert code == cli.EXIT_PARTIAL


def test_all_failed_returns_two(tmp_path: Path) -> None:
    """一个都转不成 → 2，而不是「部分失败」的 1。"""
    src = tmp_path / "in"
    src.mkdir()
    shutil.copyfile(SAMPLES / "sample_basic.docx", src / "x.docx")
    (src / "x.docx").write_bytes(b"broken")

    code = cli.main(["to-pdf", str(src), "-o", str(tmp_path / "out"), "--no-qc"])
    assert code == cli.EXIT_FATAL


def test_wrong_command_is_not_silent(tmp_path: Path) -> None:
    """把 .pdf 交给 to-pdf：必须是「有理由的跳过」，不能装作没看见。"""
    src = tmp_path / "in"
    src.mkdir()
    shutil.copyfile(PDF_SEED, src / "a.pdf")
    out = tmp_path / "out"

    code = cli.main(["to-pdf", str(src / "a.pdf"), "-o", str(out), "--no-qc"])
    assert code == cli.EXIT_OK  # 只有跳过项，按 §4.4 仍是 0
    report = json.loads((out / "_report.json").read_text(encoding="utf-8"))
    row = report["results"][0]
    assert row["status"] == "skipped"
    assert row["reason"] == "wrong_direction"
    assert row["error_message"]
