"""COM 引擎的判定逻辑——不需要真的装 Word。

这几条判断直接决定「重建实例后重试」还是「这个文件就是坏的」：
判错一次，要么白等一次 120 s 超时，要么把本来能救回来的文件记成失败。
"""

from __future__ import annotations

import pytest

from docconv.engines import com_word as cw


# ---------------------------------------------------------------- 引擎是否已死
@pytest.mark.parametrize("code", sorted(cw.DEAD_HRESULTS))
def test_every_dead_hresult_is_recognized(code: int) -> None:
    assert cw.is_engine_dead(code) is True


def test_signed_form_of_hresult_is_recognized() -> None:
    """pywin32 抛出的 hresult 可能是负数，判断前必须与 0xFFFFFFFF 取与。"""
    signed = 0x800706BA - 2**32
    assert cw.is_engine_dead(signed) is True


@pytest.mark.parametrize("code", [0x800A0000, 0x00000000, 0x80070002])  # 文件/路径类错误
def test_normal_errors_are_not_engine_death(code: int) -> None:
    """「文件可能已经损坏」不能当成引擎死了——重试只会白等一次超时。"""
    assert cw.is_engine_dead(code) is False


def test_hresult_is_found_through_exception_chain() -> None:
    inner = RuntimeError("RPC 服务器不可用")
    inner.hresult = 0x800706BA  # type: ignore[attr-defined]
    outer = RuntimeError("Documents.Open 失败")
    outer.__cause__ = inner
    assert cw.is_engine_dead(outer) is True


def test_plain_exception_and_none_are_not_dead() -> None:
    assert cw.is_engine_dead(RuntimeError("没有 hresult")) is False
    assert cw.is_engine_dead(None) is False


# ---------------------------------------------------------------- 引擎身份
def test_usable_only_for_known_engines() -> None:
    word = cw.EngineInfo(kind="word", path="x", version="16.0", build="1")
    wps = cw.EngineInfo(kind="wps", path="x", version="11", build="1")
    unknown = cw.EngineInfo(kind="unknown", path="", version="", build="")
    assert (word.usable, wps.usable, unknown.usable) == (True, True, False)


@pytest.mark.parametrize(
    ("path", "kind"),
    [
        (r"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE", "word"),
        (r"C:\Program Files (x86)\Kingsoft\WPS Office\11.2\office6\wps.exe", "wps"),
        ("", "unknown"),
    ],
)
def test_identify_judges_by_path_not_name(path: str, kind: str) -> None:
    """WPS 自报 `Name` 也是 "Microsoft Word"，按名字判必然认错引擎（design.md §0）。"""

    class _App:
        Name = "Microsoft Word"  # 故意给个骗人的名字
        Path = path
        Version = "16.0"
        Build = "1"

    assert cw.identify(_App()).kind == kind


def test_identify_tolerates_missing_properties() -> None:
    """WPS 的某些版本没有 Build 属性，取值失败不能把整个预检带崩。"""

    class _Bare:
        Path = r"C:\Program Files\Microsoft Office\WINWORD.EXE"

    info = cw.identify(_Bare())
    assert info.kind == "word"
    assert info.version == "" and info.build == ""
