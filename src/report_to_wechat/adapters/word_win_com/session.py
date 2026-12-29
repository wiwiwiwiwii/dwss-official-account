"""Word COM lifecycle, instance ownership, disconnect tolerance, and handle reuse."""

from __future__ import annotations

import contextlib
import ctypes
import importlib
import importlib.util
import os
import secrets
import time
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from types import TracebackType

from report_to_wechat.adapters.word_win_com.protocols import (
    ComDocument,
    ComWordApplication,
    WD_DO_NOT_SAVE_CHANGES,
    WD_FORMAT_FILTERED_HTML,
    WD_FORMAT_XML_DOCUMENT,
)
from report_to_wechat.app.ports import (
    CommentVerificationError,
    ConversionError,
    LogCallback,
)


def _noop_log(_message: str) -> None:
    return None


def is_word_com_available() -> bool:
    """Return True when pywin32 (`win32com` + `pythoncom`) can be loaded."""
    return (
        importlib.util.find_spec("win32com") is not None
        and importlib.util.find_spec("pythoncom") is not None
    )


def close_document(
    doc: ComDocument | None,
    *,
    on_log: LogCallback = _noop_log,
) -> None:
    """Close a Word document without saving; failures warn only."""
    if doc is None:
        return
    try:
        doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
    except Exception as exc:  # noqa: BLE001 - COM close fail-soft boundary
        on_log(f"  [warn] Word document close failed: {type(exc).__name__}: {exc}")


def window_title_matches_caption(title: str, caption: str) -> bool:
    """Return True iff `title` is an exact Word caption match (never a prefix/substring)."""
    if not caption:
        return False
    return title == caption or title.endswith(f" - {caption}")


def _is_winword_pid(pid: int) -> bool:
    windll = getattr(ctypes, "windll", None)
    if windll is None or pid <= 0:
        return False
    kernel32 = windll.kernel32
    handle = kernel32.OpenProcess(0x1000, False, pid)
    if not handle:
        return False
    try:
        size = ctypes.c_ulong(1024)
        image = ctypes.create_unicode_buffer(1024)
        ok = kernel32.QueryFullProcessImageNameW(handle, 0, image, ctypes.byref(size))
        return bool(ok and image.value.lower().endswith("\\winword.exe"))
    finally:
        kernel32.CloseHandle(handle)


def _find_marked_word_pids(caption: str) -> list[int]:
    windll = getattr(ctypes, "windll", None)
    if windll is None or not caption:
        return []
    user32 = windll.user32
    found: list[int] = []
    winfunc = getattr(ctypes, "WINFUNCTYPE", None)
    if winfunc is None:
        return []

    def visit(hwnd: int, _lparam: int) -> bool:
        name = ctypes.create_unicode_buffer(64)
        user32.GetClassNameW(hwnd, name, 64)
        if name.value == "OpusApp":
            title = ctypes.create_unicode_buffer(512)
            user32.GetWindowTextW(hwnd, title, 512)
            if window_title_matches_caption(title.value, caption):
                pid = ctypes.c_ulong()
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                if pid.value and _is_winword_pid(int(pid.value)):
                    found.append(int(pid.value))
        return True

    callback = winfunc(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)(visit)
    user32.EnumWindows(callback, 0)
    return sorted(set(found))


def _terminate_winword_pid(pid: int) -> bool:
    windll = getattr(ctypes, "windll", None)
    if windll is None:
        return False
    kernel32 = windll.kernel32
    handle = kernel32.OpenProcess(0x0001 | 0x1000, False, pid)
    if not handle:
        return False
    try:
        size = ctypes.c_ulong(1024)
        image = ctypes.create_unicode_buffer(1024)
        ok = kernel32.QueryFullProcessImageNameW(handle, 0, image, ctypes.byref(size))
        if ok and image.value.lower().endswith("\\winword.exe"):
            return bool(kernel32.TerminateProcess(handle, 1))
        return False
    finally:
        kernel32.CloseHandle(handle)


def _matching_owned_pids(
    caption: str,
    expected_pid: int | None,
    find_pids: Callable[[str], list[int]],
) -> list[int]:
    pids = find_pids(caption)
    if expected_pid is not None:
        return [pid for pid in pids if pid == expected_pid]
    return pids if len(pids) == 1 else []


def end_marked_word(
    caption: str,
    *,
    wait_seconds: float = 10.0,
    expected_pid: int | None = None,
) -> bool:
    """Terminate the verified worker-owned WINWORD.EXE matching `caption` exactly."""
    if not caption or getattr(ctypes, "windll", None) is None:
        return False
    ended = False
    deadline = time.monotonic() + wait_seconds
    while True:
        targets = _matching_owned_pids(caption, expected_pid, _find_marked_word_pids)
        for pid in targets:
            ended = _terminate_winword_pid(pid) or ended
        remaining = _matching_owned_pids(caption, expected_pid, _find_marked_word_pids)
        if not remaining or time.monotonic() >= deadline:
            return ended
        time.sleep(0.5)


@dataclass(frozen=True, slots=True)
class ComRuntime:
    """Injectable COM runtime hooks for deterministic cross-platform unit tests."""

    dispatch_word: Callable[[], ComWordApplication]
    co_initialize: Callable[[], None]
    co_uninitialize: Callable[[], None]
    reap_marked_word: Callable[[str, float], bool]
    find_marked_word_pids: Callable[[str], list[int]] = _find_marked_word_pids


def _default_dispatch_word() -> ComWordApplication:
    client = importlib.import_module("win32com.client")
    app: ComWordApplication = client.DispatchEx("Word.Application")
    return app


def _default_co_initialize() -> None:
    pythoncom = importlib.import_module("pythoncom")
    pythoncom.CoInitialize()


def _default_co_uninitialize() -> None:
    pythoncom = importlib.import_module("pythoncom")
    pythoncom.CoUninitialize()


def _default_reap(caption: str, wait_seconds: float) -> bool:
    return end_marked_word(caption, wait_seconds=wait_seconds)


def _default_runtime() -> ComRuntime:
    if not is_word_com_available():
        raise ConversionError(
            "缺少依赖包：pywin32。请在工作台安装缺失依赖，"
            "或手动执行：py -3 -m pip install pywin32 beautifulsoup4"
        )
    return ComRuntime(
        dispatch_word=_default_dispatch_word,
        co_initialize=_default_co_initialize,
        co_uninitialize=_default_co_uninitialize,
        reap_marked_word=_default_reap,
    )


class WordSession:
    """Managed single-worker Microsoft Word COM session with ownership marking."""

    def __init__(
        self,
        *,
        image_ppi: int = 220,
        marker_token: str = "",
        on_log: LogCallback = _noop_log,
        com_runtime: ComRuntime | None = None,
    ) -> None:
        self.word: ComWordApplication | None = None
        self.image_ppi = image_ppi
        self._marker_token = marker_token
        self._on_log = on_log
        self._runtime = com_runtime
        self._com_initialized = False
        self._ppi_warning_shown = False
        self._caption = ""
        self._owned_pid: int | None = None

    @property
    def owned_pid(self) -> int | None:
        """Verified Word PID captured after successfully marking the window caption."""
        return self._owned_pid

    def __enter__(self) -> WordSession:
        runtime = self._runtime or _default_runtime()
        self._runtime = runtime
        runtime.co_initialize()
        self._com_initialized = True
        try:
            self._start()
            return self
        except Exception as exc:
            self.__exit__(type(exc), exc, exc.__traceback__)
            raise

    def _start(self) -> None:
        assert self._runtime is not None  # noqa: S101 - initialized in __enter__
        word = self._runtime.dispatch_word()
        self.word = word
        word.AutomationSecurity = 3
        word.Visible = False
        word.DisplayAlerts = 0
        self._mark_word_window()

    def _capture_owned_pid(self) -> None:
        if not self._caption or self._owned_pid is not None or self._runtime is None:
            return
        with contextlib.suppress(Exception):
            pids = self._runtime.find_marked_word_pids(self._caption)
            if len(pids) == 1 and pids[0] > 0:
                self._owned_pid = pids[0]

    def _mark_word_window(self) -> None:
        self._caption = ""
        self._owned_pid = None
        if self.word is None:
            return
        marker = (
            self._marker_token
            or os.environ.get("WECHAT_WORKBENCH_MARKER")
            or f"{os.getpid()}-{secrets.token_hex(4)}"
        )
        candidate = f"wechat-workbench-{marker}"
        try:
            self.word.Caption = candidate
        except Exception:  # noqa: BLE001 - optional window caption marker
            return
        self._caption = candidate
        self._capture_owned_pid()

    def _reap_marked_instance(
        self,
        caption: str,
        owned_pid: int | None,
        wait_seconds: float,
    ) -> None:
        if not caption or self._runtime is None:
            return
        if self._runtime.reap_marked_word is _default_reap:
            if owned_pid is not None:
                end_marked_word(
                    caption, wait_seconds=wait_seconds, expected_pid=owned_pid
                )
            return
        self._runtime.reap_marked_word(caption, wait_seconds)

    def restart(self) -> None:
        """Recreate the owned Word COM instance after a failed export or disconnect."""
        old, self.word = self.word, None
        old_caption, self._caption = self._caption, ""
        old_pid, self._owned_pid = self._owned_pid, None
        quit_failed = old is None
        if old is not None:
            try:
                old.Quit()
            except Exception:  # noqa: BLE001 - COM Quit failure triggers reap
                quit_failed = True
        del old
        if quit_failed:
            self._reap_marked_instance(old_caption, old_pid, 10.0)
        self._start()

    def open_document(self, src: Path) -> ComDocument:
        """Open `src` read-only and delete in-memory comments before any export."""
        if self.word is None:
            raise ConversionError("Word COM session is not active.")
        document = self.word.Documents.Open(
            str(src),
            ReadOnly=True,
            AddToRecentFiles=False,
            ConfirmConversions=False,
            Visible=False,
            PasswordDocument="",
            WritePasswordDocument="",
        )
        self._capture_owned_pid()
        try:
            self._strip_comments(document)
        except Exception:
            close_document(document, on_log=self._on_log)
            raise
        return document

    def _strip_comments(self, document: ComDocument) -> None:
        try:
            if int(document.Comments.Count) > 0:
                document.DeleteAllComments()
            remaining = int(document.Comments.Count)
        except Exception as exc:  # noqa: BLE001 - fail closed when comments cannot be verified
            raise CommentVerificationError(
                "无法清除或确认文档批注，为避免批注进入成品已中止转换："
                f"{type(exc).__name__}: {exc}"
            ) from exc
        if remaining != 0:
            raise CommentVerificationError(
                f"清除文档批注后仍残留 {remaining} 条批注，为避免批注进入成品已中止转换。"
            )

    def _apply_image_ppi(self, doc: ComDocument) -> None:
        if not self.image_ppi:
            return
        try:
            doc.WebOptions.PixelsPerInch = self.image_ppi
        except Exception as exc:  # noqa: BLE001 - legacy Word WebOptions fallback
            if not self._ppi_warning_shown:
                self._ppi_warning_shown = True
                self._on_log(
                    f"  [warn] Could not set image DPI to {self.image_ppi}; "
                    f"charts may export at Word's default 96 DPI. ({exc})"
                )

    def export_filtered_html_from_doc(
        self,
        doc: ComDocument,
        html_path: Path,
    ) -> None:
        """Save an already-open read-only `doc` as filtered HTML (Opus A-5 handle reuse)."""
        self._apply_image_ppi(doc)
        doc.SaveAs(str(html_path), FileFormat=WD_FORMAT_FILTERED_HTML)

    def export_filtered_html(self, src: Path, html_path: Path) -> None:
        """Open `src` and save it as filtered HTML at `html_path`."""
        doc: ComDocument | None = None
        try:
            doc = self.open_document(src)
            self.export_filtered_html_from_doc(doc, html_path)
        finally:
            close_document(doc, on_log=self._on_log)

    def export_docx(self, src: Path, docx_path: Path) -> None:
        """Convert `src` (e.g. `.doc`) to `.docx` at `docx_path`."""
        doc: ComDocument | None = None
        try:
            doc = self.open_document(src)
            doc.SaveAs(str(docx_path), FileFormat=WD_FORMAT_XML_DOCUMENT)
        finally:
            close_document(doc, on_log=self._on_log)

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        _exc: BaseException | None,
        _tb: TracebackType | None,
    ) -> None:
        try:
            self._quit_word_tolerantly(exc_type)
        finally:
            self.word = None
            if self._com_initialized and self._runtime is not None:
                with contextlib.suppress(Exception):
                    self._runtime.co_uninitialize()
                self._com_initialized = False

    def _quit_word_tolerantly(self, exc_type: type[BaseException] | None) -> None:
        if self.word is None:
            return
        try:
            self.word.Quit()
        except Exception as close_error:  # noqa: BLE001 - post-work Word disconnect tolerance
            if exc_type is None:
                self._on_log(
                    "  [warn] Word 已提前退出（常见于内存加速、清理类软件结束了后台 Word），"
                    f"本次内容已全部取得：{close_error}"
                )
            else:
                self._on_log(f"  [warn] Word close failed: {close_error}")
            self._reap_after_disconnect()

    def _reap_after_disconnect(self) -> None:
        caption, self._caption = self._caption, ""
        owned_pid, self._owned_pid = self._owned_pid, None
        if not caption or self._runtime is None:
            return
        try:
            self._reap_marked_instance(caption, owned_pid, 5.0)
        except Exception as reap_error:  # noqa: BLE001 - cleanup fail-soft
            self._on_log(f"  [warn] Word cleanup failed: {reap_error}")
