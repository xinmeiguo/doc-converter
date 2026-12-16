"""把 dist/docconv 打成 zip，供轻量安装器内嵌。

不压缩 runtime/lib 里已压缩的 DLL/whl，只做 ZIP_STORED 快速打包：
安装包本身用 deflate 会省体积，但解压慢；STORED 让安装秒完成，体积换速度。
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

src = Path(sys.argv[1]).resolve()
dst = Path(sys.argv[2]).resolve()
dst.parent.mkdir(parents=True, exist_ok=True)  # tools/inno 被 .gitignore 排除，克隆后不存在
files = sorted(p for p in src.rglob("*") if p.is_file())
print(f"packing {len(files)} files from {src}")
with zipfile.ZipFile(dst, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as z:
    for p in files:
        z.write(p, p.relative_to(src).as_posix())
print(f"payload: {dst} ({dst.stat().st_size/1024/1024:.1f} MB)")
