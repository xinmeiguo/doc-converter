"""冷启动耗时与体积实测（T6.5）。

要回答三个问题，每个都必须有数字，不能写"很快"：

1. 解释器本身多久起来（`python.exe -c pass`）——这是打包形态的固定成本。
2. CLI 从进程启动到**打出第一行输出**多久（目标 < 0.5 s）。
3. GUI 从进程启动到**窗口完成一次绘制**多久（双击后用户等的时间）。

方法：外层用 `Popen` + 读第一行，避免把 shell 启动算进去；每个场景跑 5 次，
报告**首次**（文件系统缓存冷）与**后 4 次中位数**（热启动）。只用首次会偏悲观，
只报热启动又会掩盖真实体验——两个都给。

    python tools/probe_startup.py --dist dist/docconv
"""

from __future__ import annotations

import argparse
import statistics
import subprocess
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

# GUI 探针：在子进程里计时到「窗口 show + 绘制一次」。
# 为什么用 grab()：它会强制走一次完整的 paintEvent，否则 processEvents 之后
# 窗口可能还只是"已创建但未画"，量出来的时间偏乐观。
GUI_SCRIPT = r"""
import sys, time
t0 = time.perf_counter()
from PySide6.QtWidgets import QApplication
from docconv.gui import theme
from docconv.gui.window import MainWindow
app = QApplication(sys.argv)
app.setStyle("Fusion")
app.setStyleSheet(theme.QSS)
w = MainWindow()
w.show()
app.processEvents()
app.processEvents()
w.grab()                      # 触发一次真实绘制
print(f"{time.perf_counter() - t0:.4f}", flush=True)
"""


def one_run(cmd: list[str], cwd: Path, env: dict | None = None) -> tuple[float, str]:
    """返回（到第一行输出的秒数，第一行内容）。"""
    t0 = time.perf_counter()
    p = subprocess.Popen(
        cmd,
        cwd=str(cwd),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )
    assert p.stdout is not None
    line = p.stdout.readline()
    dt = time.perf_counter() - t0
    p.stdout.read()  # 排空，避免子进程写满管道阻塞
    p.wait(timeout=120)
    return dt, line.strip()


def summarize(name: str, samples: list[float], unit: str = "s") -> dict:
    first, rest = samples[0], samples[1:]
    med = statistics.median(rest) if rest else first
    jitter = max(rest) - min(rest)
    print(
        f"  {name:<34} 首次 {first:.3f}{unit}   热中位 {med:.3f}{unit}   波动 {jitter:.3f}{unit}"
    )
    return {"name": name, "first": first, "median": med, "all": samples}


def dir_size(path: Path) -> int:
    return sum(p.stat().st_size for p in path.rglob("*") if p.is_file())


def fmt(n: float) -> str:
    return f"{n / 1024 / 1024:.1f} MB"


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dist", default=str(ROOT / "dist" / "docconv"))
    ap.add_argument("--rounds", type=int, default=5)
    args = ap.parse_args()

    dist = Path(args.dist).resolve()
    py = dist / "runtime" / "python.exe"
    if not py.is_file():
        raise SystemExit(f"找不到 {py}，先跑 tools/build_dist.py")

    # 关键：把 PATH 砍到只剩系统目录，并清掉所有 PYTHON* 变量。
    # 这不是"模拟"，而是在本机复现目标机的条件——本机装了 Python，
    # 若不清干净，测出来的是"借了系统 Python 的启动"，数字没有意义。
    env = {
        "SystemRoot": r"C:\Windows",
        "WINDIR": r"C:\Windows",
        "PATH": r"C:\Windows\system32;C:\Windows",
        "TEMP": str(Path.home() / "AppData" / "Local" / "Temp"),
        "TMP": str(Path.home() / "AppData" / "Local" / "Temp"),
        "USERPROFILE": str(Path.home()),
        "LOCALAPPDATA": str(Path.home() / "AppData" / "Local"),
        "APPDATA": str(Path.home() / "AppData" / "Roaming"),
        "COMPUTERNAME": "PROBE",
    }

    print(f"产物：{dist}\n")
    print("体积：")
    total = 0
    for part in ("runtime", "lib", "src"):
        p = dist / part
        if p.is_dir():
            s = dir_size(p)
            total += s
            print(f"  {part:<10} {fmt(s):>10}")
    print(f"  {'合计':<10} {fmt(total):>10}（{total / 1024 / 1024:,.1f} MiB）\n")

    print(f"启动耗时（{args.rounds} 次）：")
    results = []

    # 1) 纯解释器
    results.append(
        summarize(
            "解释器基线 python -c pass",
            [one_run([str(py), "-c", "pass"], dist, env)[0] for _ in range(args.rounds)],
        )
    )

    # 2) CLI 到第一行输出
    results.append(
        summarize(
            "CLI doctor 首行输出",
            [one_run([str(py), "-m", "docconv.cli", "doctor"], dist, env)[0] for _ in range(args.rounds)],
        )
    )

    # 3) GUI 到首帧
    gui = [one_run([str(py), "-c", GUI_SCRIPT], dist, env)[0] for _ in range(max(3, args.rounds - 2))]
    results.append(summarize("GUI 窗口完成首帧", gui))

    print("\n判据：T6.5 目标是启动 < 0.5 s。")
    cli = results[1]["median"]
    print(f"  CLI 热启动中位 {cli:.3f}s → {'达标' if cli < 0.5 else '未达标（需说明原因）'}")
    print(f"  GUI 热启动中位 {results[2]['median']:.3f}s（含 PySide6 导入与 Qt 初始化，与 CLI 不同量级）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
