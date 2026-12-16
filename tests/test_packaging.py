"""打包元数据的一致性：**版本号与依赖不能有两份真源**。

漂移的代价都很难看，而且都是「发出去之后才发现」：

- `__version__` 改了、`tools/*.rc` 没改 → exe 属性页显示旧版本，卸载器按旧版本写注册表；
- `pyproject.toml` 与 `requirements.txt` 不一致 → `pip install docconv` 与绿色版的
  依赖集合不同，同一份代码在两台机器上表现不一样。

这些检查不需要构建，纯读文件，跑得飞快。
"""

from __future__ import annotations

import re
import tomllib
from importlib import import_module
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PYPROJECT = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))


def _requirements_txt() -> set[str]:
    """requirements.txt 里的 `名字==版本`，归一化后成集合（注释与空行跳过）。"""
    specs: set[str] = set()
    for raw in (ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines():
        line = raw.split("#", 1)[0].strip()
        if line:
            specs.add(_normalize(line))
    return specs


def _normalize(spec: str) -> str:
    """PEP 503 名字归一 + 只保留 `名字==版本`（丢掉环境标记与多余空白）。"""
    req = spec.split(";", 1)[0].strip()
    name, _, version = req.partition("==")
    return f"{name.strip().lower().replace('_', '-').replace('.', '-')}=={version.strip()}"


def test_pyproject_dependencies_match_requirements_txt() -> None:
    declared = {_normalize(dep) for dep in PYPROJECT["project"]["dependencies"]}
    assert declared == _requirements_txt(), (
        "pyproject.toml 的 dependencies 与 requirements.txt 必须完全一致：\n"
        f"  只在 pyproject：{sorted(declared - _requirements_txt())}\n"
        f"  只在 requirements.txt：{sorted(_requirements_txt() - declared)}"
    )


def test_version_matches_windows_resource_files() -> None:
    """`__version__` 是唯一真源，两个 .rc 的 FILEVERSION 必须跟着它。"""
    from docconv import __version__

    want = tuple(int(part) for part in __version__.split(".")[:3])
    for name in ("tools/docconv_launcher.rc", "tools/docconv_setup.rc"):
        text = (ROOT / name).read_text(encoding="utf-8", errors="replace")
        match = re.search(r"^\s*FILEVERSION\s+(\d+),(\d+),(\d+),(\d+)", text, re.MULTILINE)
        assert match, f"{name} 里找不到 FILEVERSION"
        got = tuple(int(part) for part in match.groups()[:3])
        assert got == want, f"{name} 的 FILEVERSION {got} ≠ __version__ {want}"


def test_version_matches_installer_registration() -> None:
    """安装器写进注册表的 DisplayVersion 也必须一致（否则「设置 → 应用」显示旧版本）。"""
    from docconv import __version__

    text = (ROOT / "tools" / "docconv_setup.rs").read_text(encoding="utf-8", errors="replace")
    match = re.search(r'reg_write_uninstall\(&target,\s*"([^"]+)"\)', text)
    assert match, "docconv_setup.rs 里找不到 reg_write_uninstall 的版本字面量"
    assert match.group(1) == __version__


def test_declared_entry_points_are_importable() -> None:
    """`[project.scripts]` / `[project.gui-scripts]` 指向的函数必须真的存在。"""
    targets = [
        *PYPROJECT["project"].get("scripts", {}).values(),
        *PYPROJECT["project"].get("gui-scripts", {}).values(),
    ]
    assert targets, "pyproject.toml 没有声明任何入口点"
    for target in targets:
        module, _, attr = target.partition(":")
        obj = getattr(import_module(module), attr, None)
        assert callable(obj), f"入口点 {target} 指向的东西不可调用"
