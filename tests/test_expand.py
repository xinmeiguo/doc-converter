"""输入展开与输出命名（T4.1 / T4.2）。

这两条是批处理的地基，也最容易出「静默」的错：
  - 没转的文件在报告里查不到 → 用户以为全转完了；
  - 同一批里两个同名文件算出同一个目标路径 → 后者覆盖前者，产物少了一半还没人知道。

所以测试只盯这两件事：**每一类输入都有归宿**、**每一份产物都有独占的路径**。
"""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest

from docconv.models import JobKind, Status
from docconv.util import paths as upaths


def _touch(p: Path, size: int = 8) -> Path:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(b"x" * size)
    return p


# ---------------------------------------------------------------- 展开
def test_file_and_dir_and_recursive(tmp_path: Path) -> None:
    (tmp_path / "a.docx").write_bytes(b"a")
    sub = tmp_path / "sub"
    _touch(sub / "b.docx")
    _touch(sub / "deep" / "c.docx")

    flat_files, _ = upaths.expand([tmp_path], suffixes=upaths.DOCX_SUFFIXES)
    assert [p.name for p in flat_files] == ["a.docx"]  # 默认只扫一层

    deep, _ = upaths.expand([tmp_path], suffixes=upaths.DOCX_SUFFIXES, recursive=True)
    assert [p.name for p in deep] == ["a.docx", "b.docx", "c.docx"]


def test_office_lock_and_hidden_ignored(tmp_path: Path) -> None:
    _touch(tmp_path / "real.docx")
    _touch(tmp_path / "~$real.docx")  # Office 打开时生成的锁文件
    _touch(tmp_path / ".hidden.docx")
    files, _ = upaths.expand([tmp_path], suffixes=upaths.DOCX_SUFFIXES)
    assert [p.name for p in files] == ["real.docx"]


def test_venv_and_out_dir_pruned(tmp_path: Path) -> None:
    """`out` 只能按**传入的绝对路径**排除，不能按名字匹配——否则名叫 out 的输入目录会被整棵跳过。"""
    _touch(tmp_path / "src" / "a.docx")
    _touch(tmp_path / "out" / "b.docx")  # 输出目录里的旧产物，不该被当输入
    _touch(tmp_path / "keep" / "out" / "c.docx")  # 名字叫 out，但它是正经输入

    files, _ = upaths.expand(
        [tmp_path / "src", tmp_path / "keep"],
        suffixes=upaths.DOCX_SUFFIXES,
        recursive=True,
        exclude=[tmp_path / "out"],
    )
    assert sorted(p.name for p in files) == ["a.docx", "c.docx"]


@pytest.mark.parametrize(
    ("name", "reason"),
    [
        ("old.doc", "legacy_doc"),
        ("new.docx", "empty_file"),
        ("wrong.pdf", "wrong_direction"),
    ],
)
def test_bad_inputs_become_skips_not_silence(tmp_path: Path, name: str, reason: str) -> None:
    """显式点名的文件一定要有归宿。目录扫描则只认「同名族」的扩展名——
    混在目录里的 .xlsx 不该刷出几百条无关条目。"""
    ok = _touch(tmp_path / "ok.docx")
    bad = tmp_path / name
    if name.endswith(".docx"):
        bad.write_bytes(b"")  # 0 字节
    else:
        _touch(bad)

    files, skips = upaths.expand([ok, bad], suffixes=upaths.DOCX_SUFFIXES, near_miss=upaths.NEAR_MISS)
    assert [p.name for p in files] == ["ok.docx"]
    assert [(s.path.name, s.reason) for s in skips] == [(name, reason)]
    if reason == "legacy_doc":
        assert "另存为" in skips[0].hint  # 报告里要告诉用户怎么解决，而不是只报错


def test_dir_scan_ignores_unrelated_extensions(tmp_path: Path) -> None:
    _touch(tmp_path / "a.docx")
    _touch(tmp_path / "b.xlsx")
    _touch(tmp_path / "c.txt")
    files, skips = upaths.expand(
        [tmp_path], suffixes=upaths.DOCX_SUFFIXES, near_miss=upaths.NEAR_MISS
    )
    assert [p.name for p in files] == ["a.docx"]
    assert skips == []


def test_missing_path_is_reported(tmp_path: Path) -> None:
    _, skips = upaths.expand([tmp_path / "nope"], suffixes=upaths.DOCX_SUFFIXES)
    assert [s.reason for s in skips] == ["not_found"]


def test_duplicate_input_counted_once(tmp_path: Path) -> None:
    f = _touch(tmp_path / "a.docx")
    files, _ = upaths.expand([f, tmp_path, f], suffixes=upaths.DOCX_SUFFIXES)
    assert len(files) == 1


# ---------------------------------------------------------------- 命名
def test_keeps_relative_structure(tmp_path: Path) -> None:
    out = tmp_path / "out"
    src = _touch(tmp_path / "in" / "B" / "x.docx")
    dst, collided = upaths.plan_dst(src, tmp_path / "in", out, ".pdf")
    assert dst == out / "B" / "x.pdf"
    assert collided is False


def test_flat_names(tmp_path: Path) -> None:
    src = _touch(tmp_path / "in" / "B" / "x.docx")
    dst, _ = upaths.plan_dst(src, tmp_path / "in", tmp_path / "out", ".pdf", flat=True)
    assert dst == tmp_path / "out" / "x.pdf"


def test_existing_file_gets_suffix(tmp_path: Path) -> None:
    out = tmp_path / "out"
    _touch(out / "x.pdf")
    src = _touch(tmp_path / "in" / "x.docx")
    dst, collided = upaths.plan_dst(src, tmp_path / "in", out, ".pdf")
    assert dst == out / "x_1.pdf"
    assert collided is True


def test_same_batch_collision_reserved_in_memory(tmp_path: Path) -> None:
    """`--flat` 下 `a/x.docx` 与 `b/x.docx` 都会算出 `out/x.pdf`。

    只看磁盘的话两个任务会拿到同一个路径（此时文件都还没生成），后一个覆盖前一个。
    这条测试就是钉住那个 `taken` 集合。
    """
    out = tmp_path / "out"
    a = _touch(tmp_path / "in" / "a" / "x.docx")
    b = _touch(tmp_path / "in" / "b" / "x.docx")
    taken: set[Path] = set()

    d1, c1 = upaths.plan_dst(a, tmp_path / "in", out, ".pdf", flat=True, taken=taken)
    d2, c2 = upaths.plan_dst(b, tmp_path / "in", out, ".pdf", flat=True, taken=taken)
    assert (d1.name, c1) == ("x.pdf", False)
    assert (d2.name, c2) == ("x_1.pdf", True)
    assert d1 != d2


def test_source_never_touched(tmp_path: Path) -> None:
    """规划阶段只读不写：源文件的 mtime 与内容必须原样（T4.2 的硬条件）。"""
    src = _touch(tmp_path / "in" / "x.docx", size=1234)
    before = (src.stat().st_mtime_ns, hashlib.sha256(src.read_bytes()).hexdigest())

    taken: set[Path] = set()
    for _ in range(3):
        upaths.plan_dst(src, tmp_path / "in", tmp_path / "out", ".pdf", taken=taken)

    after = (src.stat().st_mtime_ns, hashlib.sha256(src.read_bytes()).hexdigest())
    assert after == before
    assert not (tmp_path / "out").exists(), "规划阶段不该创建输出目录"


# ---------------------------------------------------------------- CLI 合同
def test_dry_run_count_matches_actual(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    """`--dry-run` 打印的条数必须等于真正执行后的报告条数（T4.1 验收）。"""
    from docconv import cli

    src = tmp_path / "in"
    _touch(src / "a.pdf")
    _touch(src / "b.pdf")
    (src / "c.pdf").write_bytes(b"")  # 0 字节 → 跳过项，也要算进「共 N 个」

    assert cli.main(["to-docx", str(src), "-o", str(tmp_path / "out"), "--dry-run"]) == cli.EXIT_OK
    planned = capsys.readouterr().out.split("共 ")[-1].split(" 个")[0]
    assert planned == "3"

    assert cli.main(["to-docx", str(src), "-o", str(tmp_path / "out"), "--no-qc"]) in (
        cli.EXIT_OK,
        cli.EXIT_PARTIAL,
        cli.EXIT_FATAL,
    )
    import json

    report = json.loads((tmp_path / "out" / "_report.json").read_text(encoding="utf-8"))
    assert report["summary"]["total"] == 3 == int(planned)


def test_dry_run_does_not_create_out_dir(tmp_path: Path) -> None:
    from docconv import cli

    _touch(tmp_path / "in" / "a.pdf")
    cli.main(["to-docx", str(tmp_path / "in"), "-o", str(tmp_path / "out"), "--dry-run"])
    assert not (tmp_path / "out").exists()


def test_empty_batch_is_fatal(tmp_path: Path) -> None:
    from docconv import cli

    (tmp_path / "in").mkdir()
    assert cli.main(["to-pdf", str(tmp_path / "in"), "-o", str(tmp_path / "out")]) == cli.EXIT_FATAL


def test_batch_dispatches_by_extension(tmp_path: Path) -> None:
    from docconv import cli

    _touch(tmp_path / "in" / "a.docx")
    _touch(tmp_path / "in" / "b.pdf")
    plan = cli._plan([tmp_path / "in"], cli.Config(), docx=True, pdf=True, recursive=True)
    kinds = {j.src.name: j.kind for j in plan.jobs}
    assert kinds == {"a.docx": JobKind.DOCX2PDF, "b.pdf": JobKind.PDF2DOCX}


def test_skip_row_carries_hint(tmp_path: Path) -> None:
    from docconv import cli

    _touch(tmp_path / "in" / "x.doc")
    plan = cli._plan([tmp_path / "in"], cli.Config(), docx=True, pdf=False, recursive=True)
    assert len(plan.skipped) == 1
    row = plan.skipped[0]
    assert row.status is Status.SKIPPED
    assert row.reason == "legacy_doc"
    assert row.error_message, "跳过行必须带「怎么办」的提示，不能只有一个原因码"


# ---------------------------------------------------------------- 计划按方向过滤（P2）
def test_plan_only_keeps_one_direction(tmp_path: Path) -> None:
    """界面按方向启动时用的是 `Plan.only()`，而不是再扫一遍盘。"""
    from docconv import cli

    src = tmp_path / "in"
    _touch(src / "a.docx")
    _touch(src / "b.pdf")
    _touch(src / "old.doc")

    plan = cli._plan([src], cli.Config(), docx=True, pdf=True, recursive=True)

    only_docx = plan.only(JobKind.DOCX2PDF)
    assert [j.src.name for j in only_docx.jobs] == ["a.docx"]
    # 旧格式只有 DOCX 方向才该报（它的归宿是「另存为 .docx」）
    assert [r.job.src.name for r in only_docx.skipped] == ["old.doc"]

    only_pdf = plan.only(JobKind.PDF2DOCX)
    assert [j.src.name for j in only_pdf.jobs] == ["b.pdf"]
    assert only_pdf.skipped == []


# ---------------------------------------------------------------- 扫描成本（P2）
def test_scan_prunes_ignored_dirs(tmp_path: Path) -> None:
    """`.venv` 与输出目录在目录层就剪掉：不进则不 stat，也不产生跳过条目。"""
    from docconv import cli

    src = tmp_path / "in"
    _touch(src / "a.docx")
    _touch(src / ".venv" / "b.docx")
    _touch(src / "out" / "c.docx")

    cfg = cli.Config()
    cfg.out_dir = src / "out"
    plan = cli._plan([src], cfg, docx=True, pdf=True, recursive=True)

    assert [j.src.name for j in plan.jobs] == ["a.docx"]
    assert plan.skipped == [], "被剪掉的目录不该以「跳过」的名义出现在报告里"


def test_scan_does_not_resolve_every_file(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """逐文件 `Path.resolve()` 曾让 2000 个文件的扫描花 10 s（单次约 0.46 ms）。

    现在只解析「输入根」和「排除根」各一次。这条用例钉住这个复杂度，
    否则将来谁再写一个 `p.resolve()` 进去，大目录又会静默变慢。
    """
    src = tmp_path / "in"
    for i in range(20):
        _touch(src / f"f{i}.docx")

    calls: list[Path] = []
    real_resolve = Path.resolve

    def counting_resolve(self, *args, **kwargs):
        calls.append(self)
        return real_resolve(self, *args, **kwargs)

    monkeypatch.setattr(Path, "resolve", counting_resolve)
    files, skips = upaths.expand(
        [src], suffixes=upaths.DOCX_SUFFIXES, exclude=[tmp_path / "out"]
    )

    assert len(files) == 20 and skips == []
    assert len(calls) <= 2, f"扫描不应逐文件 resolve（实际 {len(calls)} 次）"


def test_explicit_lock_and_hidden_files_are_skipped(tmp_path: Path) -> None:
    """显式点名的 Office 锁文件 / 隐藏文件：既不能硬转，也不能静默吞掉。

    回归用例：P2 重写扫描逻辑时，忽略判断只留在了目录遍历里，显式文件那条路径漏掉了——
    `~$x.docx` 会被当正文去转换，最后报一句「文件可能已经损坏」，既慢又误导。
    """
    real = _touch(tmp_path / "real.docx")
    lock = _touch(tmp_path / "~$real.docx")
    hidden = _touch(tmp_path / ".hidden.docx")

    files, skips = upaths.expand([real, lock, hidden], suffixes=upaths.DOCX_SUFFIXES)

    assert [p.name for p in files] == ["real.docx"]
    assert sorted((s.path.name, s.reason) for s in skips) == [
        (".hidden.docx", "ignored_file"),
        ("~$real.docx", "ignored_file"),
    ]
    assert all(s.hint for s in skips), "跳过项必须说明为什么（模块第一条规定：不静默丢弃）"
