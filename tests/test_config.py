"""配置层合同（design.md §6）。

钉住三件事，都是「文档说了、代码没做」的高发区：

1. 默认路径 `./config.toml` 真的会被读（曾经是只有显式 `--config` 才读）；
2. 显式指定却不存在 / 写错 / 未知键 → 必须报错，不静默退回默认值；
3. 每个键写下去都要**改变行为**（`on_conflict`、`keep_structure`、`report_missing`），
   而不是躺在配置里什么也不做——那比报错更难排查。
"""

from __future__ import annotations

import logging
from pathlib import Path

import pytest

from conftest import SAMPLES
from docconv import session
from docconv.config import Config
from docconv.models import Status


def _write_cfg(path: Path, text: str) -> Path:
    path.write_text(text, encoding="utf-8")
    return path


def _touch(p: Path, size: int = 8) -> Path:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(b"x" * size)
    return p


# ---------------------------------------------------------------- 加载规则
def test_default_config_in_cwd_is_loaded(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """默认路径是「当前目录的 config.toml」，不是「必须手动 --config」。"""
    _write_cfg(tmp_path / "config.toml", "[qc]\ntext_min = 0.5\n[engine]\nworkers = 3\n")
    monkeypatch.chdir(tmp_path)

    cfg = Config.load()
    assert cfg.text_min == 0.5
    assert cfg.workers == 3


def test_missing_default_config_is_not_an_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """绿色版允许直接删掉 config.toml：全部走内置默认。"""
    monkeypatch.chdir(tmp_path)
    cfg = Config.load()
    assert cfg.text_min == 0.995
    assert not (tmp_path / "config.toml").exists()


def test_explicit_missing_config_raises(tmp_path: Path) -> None:
    """显式点了名却不存在 → 报错。静默退回默认会让「我明明配了」无从查起。"""
    with pytest.raises(ValueError, match="不存在"):
        Config.load(tmp_path / "nope.toml")


def test_unknown_key_raises(tmp_path: Path) -> None:
    p = _write_cfg(tmp_path / "c.toml", "[engine]\ntimeout = 30\n")  # 正确键名是 timeout_s
    with pytest.raises(ValueError, match="未知配置项"):
        Config.load(p)


def test_toplevel_scalar_rejected(tmp_path: Path) -> None:
    """写在 `[section]` 之外的键必须报错：静默跳过等于让这份配置「半生效」。"""
    p = _write_cfg(tmp_path / "c.toml", 'dir = "out"\n')
    with pytest.raises(ValueError, match="不是配置段"):
        Config.load(p)


def test_invalid_toml_raises(tmp_path: Path) -> None:
    p = _write_cfg(tmp_path / "c.toml", "[engine\nworkers = 1\n")
    with pytest.raises(ValueError, match="不是合法 TOML"):
        Config.load(p)


@pytest.mark.parametrize(
    "text",
    [
        '[output]\non_conflict = "overwrite"\n',  # ADR-007：不提供覆盖
        '[engine]\ndocx2pdf = "libreoffice"\n',
        "[engine]\nworkers = 0\n",
        "[engine]\ntimeout_s = 0\n",
        "[qc]\ntext_min = 1.5\n",
        "[qc]\ntable_min = \"high\"\n",
    ],
)
def test_invalid_values_raise(tmp_path: Path, text: str) -> None:
    p = _write_cfg(tmp_path / "c.toml", text)
    with pytest.raises(ValueError):
        Config.load(p)


def test_reserved_key_warns_instead_of_silence(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    """`allow_virtual_printer` 对应 ADR-011 的打印降级，尚未实现：告警，不装作生效。"""
    p = _write_cfg(tmp_path / "c.toml", "[engine]\nallow_virtual_printer = false\n")
    with caplog.at_level(logging.WARNING, logger="docconv.config"):
        Config.load(p)
    assert "尚未实现" in caplog.text


# ---------------------------------------------------------------- 键 → 行为
def test_keep_structure_false_flattens_output(tmp_path: Path) -> None:
    """`[output] keep_structure = false` 等价于 `--flat`，且与 `flat` 不是两份真源。"""
    cfg = Config.load(_write_cfg(tmp_path / "c.toml", "[output]\nkeep_structure = false\n"))
    cfg.out_dir = tmp_path / "out"
    assert cfg.flat is True

    _touch(tmp_path / "in" / "sub" / "x.docx")
    plan = session.build_plan([tmp_path / "in"], cfg, docx=True, pdf=False, recursive=True)
    assert [j.dst for j in plan.jobs] == [(tmp_path / "out" / "x.pdf").resolve()]


def test_on_conflict_fail_skips_instead_of_renaming(tmp_path: Path) -> None:
    """`on_conflict = "fail"`：重名既不覆盖也不改名，记 skipped/name_conflict 并给解法。"""
    cfg = Config.load(_write_cfg(tmp_path / "c.toml", '[output]\non_conflict = "fail"\n'))
    cfg.out_dir = tmp_path / "out"
    _touch(tmp_path / "in" / "x.docx")
    _touch(tmp_path / "out" / "x.pdf")  # 目标已被占用

    plan = session.build_plan([tmp_path / "in"], cfg, docx=True, pdf=False, recursive=True)
    assert plan.jobs == []
    assert len(plan.skipped) == 1
    row = plan.skipped[0]
    assert row.status is Status.SKIPPED
    assert row.reason == "name_conflict"
    assert row.job.dst.name == "x.pdf", "fail 档不得悄悄改成 x_1.pdf"
    assert "on_conflict=fail" in (row.error_message or "")


def test_on_conflict_suffix_is_still_the_default(tmp_path: Path) -> None:
    """默认档不能被我改坏：重名照旧追加 _1，且标记 collision。"""
    cfg = Config()
    cfg.out_dir = tmp_path / "out"
    _touch(tmp_path / "in" / "x.docx")
    _touch(tmp_path / "out" / "x.pdf")

    plan = session.build_plan([tmp_path / "in"], cfg, docx=True, pdf=False, recursive=True)
    assert [j.dst.name for j in plan.jobs] == ["x_1.pdf"]
    assert plan.jobs[0].collision is True


def test_font_report_missing_gate(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """`[fonts] report_missing = false` 要真的跳过预检（连 FontNames 都不枚举）。"""
    from docconv.engines import docx2pdf
    from docconv.engines.com_word import EngineInfo
    from docconv.util import fonts

    calls: list[str] = []

    def fake_font_names(app, cache_key=None):
        calls.append(str(cache_key))
        return set()  # 一台什么字体都没有的机器：所有声明字体都算缺失

    monkeypatch.setattr(fonts, "word_font_names", fake_font_names)
    info = EngineInfo(kind="word", path="C:/Office/WINWORD.EXE", version="16.0", build="1")
    src = SAMPLES / "font_probe.docx"

    assert docx2pdf.preflight_fonts(None, info, src, report_missing=True), "开着就该报缺失"
    assert calls, "开着时必须枚举 FontNames"

    calls.clear()
    assert docx2pdf.preflight_fonts(None, info, src, report_missing=False) == []
    assert calls == [], "关掉后连枚举都不该发生（那 0.5s 才是这个开关的价值）"


def test_shipped_config_template_passes_strict_loading(tmp_path: Path) -> None:
    """打包模板必须能被严格校验通过：否则用户第一次启动就撞「未知配置项」。"""
    import ast

    src = (Path(__file__).resolve().parents[1] / "tools" / "build_dist.py").read_text(
        encoding="utf-8"
    )
    tree = ast.parse(src)
    text = next(
        node.value.value
        for node in tree.body
        if isinstance(node, ast.Assign)
        and isinstance(node.value, ast.Constant)
        and any(isinstance(t, ast.Name) and t.id == "CONFIG_TOML" for t in node.targets)
    )

    cfg = Config.load(_write_cfg(tmp_path / "config.toml", text))
    assert cfg.out_dir == Path("out")
    assert cfg.on_conflict == "suffix"


def test_config_flag_before_subcommand_is_not_dropped() -> None:
    """argparse 会让子命令的默认值覆盖父命令参数；`--config` 必须两种位置都算数。"""
    from docconv.cli import build_parser

    p = build_parser()
    assert p.parse_args(["--config", "a.toml", "to-docx", "in"]).config == "a.toml"
    assert p.parse_args(["to-docx", "in", "--config", "b.toml"]).config == "b.toml"
    assert p.parse_args(["to-docx", "in"]).config is None
