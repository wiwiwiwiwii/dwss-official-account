"""Windows PowerPoint presentation interfaces and read-only repair."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from typing import Protocol, cast

from report_to_wechat.app.ports import SlideError


class ComPresentation(Protocol):
    """Minimal COM presentation surface needed to export PDF and close."""

    def SaveAs(self, _file_name: str, _file_format: int) -> object: ...
    def Close(self) -> object: ...


class ComPresentations(Protocol):
    """Minimal COM `Application.Presentations` collection surface."""

    @property
    def Count(self) -> int: ...
    def Open(self, _f: str, _ro: int, _u: int, _w: int) -> ComPresentation: ...


class ComPowerPointApp(Protocol):
    """Minimal COM `PowerPoint.Application` surface."""

    AutomationSecurity: int
    DisplayAlerts: int

    @property
    def Presentations(self) -> ComPresentations: ...
    def Quit(self) -> object: ...


def open_repaired(
    app: ComPowerPointApp,
    src: Path,
    open_error: Exception,
    *,
    before_invoke: Callable[[], None] | None = None,
) -> ComPresentation:
    """Retry a failed open read-only with macros disabled by the caller, or raise SlideError."""
    msg = f"PowerPoint 打不开这份文件，常规打开失败：{open_error}"
    try:
        repair: object = getattr(app.Presentations, "Open2007", None)
    except Exception as exc:
        raise SlideError(f"{msg}。修复模式打开失败：{exc}") from exc
    if not callable(repair):
        raise SlideError(f"{msg}。Open2007 修复模式不可用。") from open_error
    if before_invoke is not None:
        before_invoke()
    try:
        return cast(ComPresentation, repair(str(src), -1, 0, 0, -1))
    except Exception as exc:
        raise SlideError(f"{msg}。修复模式打开失败：{exc}") from exc
