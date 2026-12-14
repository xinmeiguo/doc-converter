"""构造 M4 验收语料：80 docx + 15 pdf + 5 异常，并给出可复核的哈希清单。

M4 出口条件写的是「100 份混合文件，一次跑完零崩溃、报告能复盘每个文件的结局、
源目录哈希前后一致」。这份脚本负责前半句，"前后一致" 由 `--verify` 复核。

用法：
    python tools/make_corpus.py --out out/m4-corpus
    python tools/make_corpus.py --out out/m4-corpus --verify   # 只复核，不重建

语料刻意做成"真实形状"而不是最小样例：
- docx 分两层子目录，用来验证 `OUT/B/x.pdf` 的相对结构是否保持；
- 两个子目录里存在**同名文件**，配合 `--flat` 就能造出命名冲突；
- 异常件覆盖三种失败面：坏包（open 失败）、加密（probe 跳过）、扫描件（probe 跳过）、
  旧格式 .doc（展开阶段跳过）、0 字节（展开阶段跳过）。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
GOLDEN = ROOT / "tests" / "golden"
DOCX_SEED = GOLDEN / "case_001_notice_form" / "src.docx"
PDF_SEED = GOLDEN / "case_004_notice_pdf" / "src.pdf"


def _sha(p: Path) -> str:
    h = hashlib.sha256()
    with p.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _fingerprint(root: Path) -> dict[str, dict]:
    """每个文件的哈希 + 大小 + mtime_ns。三者任一变化都算「源被动过」。"""
    out: dict[str, dict] = {}
    for p in sorted(root.rglob("*")):
        if not p.is_file():
            continue
        st = p.stat()
        out[p.relative_to(root).as_posix()] = {
            "sha256": _sha(p),
            "size": st.st_size,
            "mtime_ns": st.st_mtime_ns,
        }
    return out


def _make_scanned_pdf(dst: Path) -> None:
    """纯图片 PDF：没有任何文字层，probe 应判 no_text_layer 并跳过。"""
    import fitz

    png = dst.with_suffix(".tmp.png")
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 16, 16), 0)
    pix.clear_with(230)
    pix.save(str(png))
    try:
        doc = fitz.open()
        page = doc.new_page(width=595, height=842)
        page.insert_image(page.rect, filename=str(png))
        doc.save(str(dst))
        doc.close()
    finally:
        png.unlink(missing_ok=True)


def _make_encrypted_pdf(dst: Path) -> None:
    """需要打开密码的 PDF：`needs_pass` 为真，`authenticate("")` 失败 → 跳过。"""
    import fitz

    doc = fitz.open(str(PDF_SEED))
    try:
        doc.save(str(dst), encryption=fitz.PDF_ENCRYPT_AES_256, owner_pw="owner", user_pw="secret")
    finally:
        doc.close()


def build(out: Path, n_docx: int, n_pdf: int) -> None:
    if out.exists() and any(out.iterdir()):
        raise SystemExit(f"目标目录非空，拒绝覆盖：{out}（换一个 --out，或先手工清理）")
    out.mkdir(parents=True, exist_ok=True)

    # 80 份 docx：两个子目录，后 40 份与前面**同名**（配合 --flat 造重名）
    for i in range(n_docx):
        sub = out / "docs" / ("subA" if i < n_docx // 2 else "subB")
        sub.mkdir(parents=True, exist_ok=True)
        idx = i if i < n_docx // 2 else i - n_docx // 2
        shutil.copyfile(DOCX_SEED, sub / f"notice_{idx:03d}.docx")

    (out / "pdfs").mkdir(parents=True, exist_ok=True)
    for i in range(n_pdf):
        shutil.copyfile(PDF_SEED, out / "pdfs" / f"notice_{i:03d}.pdf")

    bad = out / "bad"
    bad.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(ROOT / "samples" / "broken.docx", bad / "01_broken.docx")
    (bad / "02_empty.docx").write_bytes(b"")
    # OLE 复合文档头：Word 能开，但它不是 docx 包，python-docx 读不了 → 展开阶段就跳过
    (bad / "03_legacy.doc").write_bytes(bytes.fromhex("d0cf11e0a1b11ae1") + b"\x00" * 504)
    _make_encrypted_pdf(bad / "04_encrypted.pdf")
    _make_scanned_pdf(bad / "05_scanned.pdf")


def verify(root: Path, manifest_path: Path) -> int:
    before = json.loads(manifest_path.read_text(encoding="utf-8"))
    after = _fingerprint(root)
    added = sorted(set(after) - set(before))
    removed = sorted(set(before) - set(after))
    changed = sorted(k for k in set(before) & set(after) if before[k] != after[k])

    print(f"文件数：构建时 {len(before)} → 现在 {len(after)}")
    if not (added or removed or changed):
        print("源目录指纹完全一致（内容 / 大小 / mtime 均未变）。")
        return 0
    if added:
        print(f"新增 {len(added)}：{added[:5]}…")
    if removed:
        print(f"缺失 {len(removed)}：{removed[:5]}…")
    if changed:
        print(f"被改动 {len(changed)}：{changed[:5]}…")
        for k in changed[:3]:
            print(f"  {k}: {before[k]} → {after[k]}")
    return 1


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--docs", type=int, default=80)
    ap.add_argument("--pdfs", type=int, default=15)
    ap.add_argument("--verify", action="store_true", help="只复核指纹，不重建")
    args = ap.parse_args(argv)

    manifest = args.out.with_suffix(".manifest.json")
    if args.verify:
        return verify(args.out, manifest)

    for seed in (DOCX_SEED, PDF_SEED):
        if not seed.is_file():
            print(f"缺少种子文件：{seed}", file=sys.stderr)
            return 2
    build(args.out, args.docs, args.pdfs)
    fp = _fingerprint(args.out)
    manifest.write_text(json.dumps(fp, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"已生成 {len(fp)} 个文件 → {args.out}")
    print(f"指纹清单 → {manifest}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
