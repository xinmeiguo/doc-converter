"""把 payload.zip 追加到安装器 exe 尾部，写入 32 字节索引。

尾部索引格式（末 32 字节）：
  [0..16]  MAGIC = b"DOCCONV_SETUP_01"
  [16..24] payload 在 exe 内的起始偏移（u64 LE）
  [24..32] payload 长度（u64 LE）

安装器运行时从自身尾部读索引，seek 到偏移处解包，无需外部文件。
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

MAGIC = b"DOCCONV_SETUP_01"


def build(raw_exe: Path, payload: Path, out: Path) -> None:
    data = payload.read_bytes()
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("wb") as f:
        shutil.copyfileobj(raw_exe.open("rb"), f)
        off = f.tell()
        f.write(data)
        f.write(MAGIC)
        f.write(off.to_bytes(8, "little"))
        f.write(len(data).to_bytes(8, "little"))
    print(f"installer: {out} ({out.stat().st_size / 1024 / 1024:.1f} MB, payload at {off})")


def verify(exe: Path) -> None:
    size = exe.stat().st_size
    with exe.open("rb") as f:
        f.seek(size - 32)
        tail = f.read(32)
    assert tail[:16] == MAGIC, "bad magic"
    off = int.from_bytes(tail[16:24], "little")
    length = int.from_bytes(tail[24:32], "little")
    assert off + length == size - 32, f"bad index: off={off} len={length} size={size}"
    print(f"verified: payload {length / 1024 / 1024:.1f} MB at offset {off}")


if __name__ == "__main__":
    if sys.argv[1] == "--verify":
        verify(Path(sys.argv[2]))
    else:
        build(Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3]))
