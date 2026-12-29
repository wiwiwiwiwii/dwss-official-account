"""Windows platform adapter implementing `PlatformHost` and Win32 process/console helpers.

Safe to import and unit-test on non-Windows hosts via an injectable `Win32Backend`.
Uses Win32 `ctypes` (`CreateToolhelp32Snapshot`, `QueryFullProcessImageNameW`,
`GlobalMemoryStatusEx`, `EnumWindows`) instead of spawning `tasklist.exe` (W8).
"""

from __future__ import annotations

import ctypes
import importlib
import os
import re
import subprocess
import sys
import tempfile
import time
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol, runtime_checkable

from report_to_wechat.adapters.win32_bindings import (
    MemoryStatusEx,
    NativeCallable,
    ProcessEntry32W,
    configure_function,
    find_callable,
    get_last_error,
    load_win_dll,
)
from report_to_wechat.app.ports import (
    AppPaths,
    CancelPredicate,
    DependencyRow,
    PlatformKind,
)
from report_to_wechat.domain.diagnostics import RESIDENT_TOOLS_RE

APP_DIR_NAME = "报告转公众号"
NO_WINDOW_FLAG = 0x08000000
INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value
SUBPROCESS_TIMEOUT_S = 15.0


@dataclass(frozen=True, slots=True)
class WindowRecord:
    """Minimal top-level window descriptor returned by Win32 window enumeration."""

    pid: int
    class_name: str
    title: str
    visible: bool


@dataclass(frozen=True, slots=True)
class MemorySnapshot:
    """Physical memory usage percentage and total bytes from `GlobalMemoryStatusEx`."""

    memory_load_pct: int
    total_phys_bytes: int


class Win32Backend(Protocol):
    """Injectable OS operations boundary for Windows registry, process, and GUI APIs."""

    def registry_key_exists(self, root: str, subkey: str) -> bool: ...
    def registry_read_value(
        self, root: str, subkey: str, value_name: str | None = None
    ) -> str | None: ...
    def file_exists(self, path: str) -> bool: ...
    def list_process_names(self) -> list[str]: ...
    def query_process_image_name(self, pid: int) -> str | None: ...
    def is_process_alive(self, pid: int) -> bool: ...
    def enum_windows(self) -> tuple[bool, list[WindowRecord]]: ...
    def query_memory_status(self) -> MemorySnapshot | None: ...
    def run_taskkill(self, pid: int, *, tree: bool) -> None: ...
    def message_box(self, title: str, message: str) -> None: ...


@runtime_checkable
class _ContextKey(Protocol):
    def __enter__(self) -> object: ...
    def __exit__(
        self, _exc_type: object, _exc_val: object, _exc_tb: object
    ) -> object: ...


def _open_reg(root: str, subkey: str) -> tuple[object, _ContextKey] | None:
    try:
        winreg = importlib.import_module("winreg")
    except ImportError:
        return None
    hive: object = getattr(winreg, root, None)
    open_key = find_callable(winreg, "OpenKey")
    if hive is None or open_key is None:
        return None
    try:
        ctx = open_key(hive, subkey)
    except OSError:
        return None
    return (winreg, ctx) if isinstance(ctx, _ContextKey) else None


def _open_proc(k32: object, pid: int) -> tuple[object | None, NativeCallable | None]:
    open_fn = find_callable(k32, "OpenProcess")
    close_fn = find_callable(k32, "CloseHandle")
    if not (open_fn and close_fn):
        return None, None
    configure_function(open_fn, res=ctypes.c_void_p)
    configure_function(close_fn, [ctypes.c_void_p])
    return open_fn(0x1000, False, pid), close_fn


def _enum_windows_win32(u32: object) -> tuple[bool, list[WindowRecord]]:
    wfunc = ctypes.__dict__.get("WINFUNCTYPE")
    enum_fn = find_callable(u32, "EnumWindows")
    pid_fn = find_callable(u32, "GetWindowThreadProcessId")
    vis_fn = find_callable(u32, "IsWindowVisible")
    cls_fn = find_callable(u32, "GetClassNameW")
    txt_fn = find_callable(u32, "GetWindowTextW")
    if not (
        isinstance(wfunc, NativeCallable)
        and enum_fn
        and pid_fn
        and vis_fn
        and cls_fn
        and txt_fn
    ):
        return False, []
    records: list[WindowRecord] = []
    failed = False

    def visit(hwnd: int, _lp: int) -> bool:
        nonlocal failed
        owner = ctypes.c_uint32()
        pid_fn(hwnd, ctypes.byref(owner))
        vis = bool(vis_fn(hwnd))
        cls_buf = ctypes.create_unicode_buffer(64)
        cls_ok = bool(cls_fn(hwnd, cls_buf, 64))
        if vis and not cls_ok:
            failed = True
            return False
        txt_buf = ctypes.create_unicode_buffer(512)
        txt_fn(hwnd, txt_buf, 512)
        records.append(
            WindowRecord(int(owner.value), cls_buf.value, txt_buf.value, vis)
        )
        return True

    cb = wfunc(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    if not isinstance(cb, NativeCallable):
        return False, []
    return bool(enum_fn(cb(visit), 0)) and not failed, records


class DefaultWin32Backend:
    """Production Win32 backend using `ctypes`, `winreg`, and `taskkill`."""

    def registry_key_exists(self, root: str, subkey: str) -> bool:
        """Check existence of `root\\subkey` using `winreg.OpenKey`."""
        opened = _open_reg(root, subkey)
        if opened is None:
            return False
        with opened[1]:
            return True

    def registry_read_value(
        self, root: str, subkey: str, value_name: str | None = None
    ) -> str | None:
        """Read a Windows registry string value or return None on error."""
        opened = _open_reg(root, subkey)
        if opened is None:
            return None
        reader = find_callable(
            opened[0], "QueryValue" if value_name is None else "QueryValueEx"
        )
        if reader is None:
            return None
        try:
            with opened[1] as key:
                raw = reader(key, value_name)
        except OSError:
            return None
        if value_name is None:
            return str(raw) if raw is not None else None
        return str(raw[0]) if isinstance(raw, tuple) and raw else None

    def file_exists(self, path: str) -> bool:
        """Return True when `path` points to an existing local file."""
        try:
            return Path(path).is_file()
        except OSError:
            return False

    def list_process_names(self) -> list[str]:
        """Enumerate process image names via `CreateToolhelp32Snapshot`."""
        k32 = load_win_dll("kernel32")
        snap_fn, close_fn = (
            find_callable(k32, "CreateToolhelp32Snapshot"),
            find_callable(k32, "CloseHandle"),
        )
        first_fn = find_callable(k32, "Process32FirstW")
        next_fn = find_callable(k32, "Process32NextW")
        if not (snap_fn and first_fn and next_fn and close_fn):
            return []
        configure_function(snap_fn, res=ctypes.c_void_p)
        configure_function(close_fn, [ctypes.c_void_p])
        snap = snap_fn(0x00000002, 0)
        if not snap or snap == INVALID_HANDLE_VALUE:
            return []
        names: list[str] = []
        try:
            entry = ProcessEntry32W(dwSize=ctypes.sizeof(ProcessEntry32W))
            ok = first_fn(snap, ctypes.byref(entry))
            while ok:
                if entry.szExeFile:
                    names.append(entry.szExeFile)
                ok = next_fn(snap, ctypes.byref(entry))
        finally:
            close_fn(snap)
        return names

    def query_process_image_name(self, pid: int) -> str | None:
        """Query executable basename of `pid` via `QueryFullProcessImageNameW`."""
        k32 = load_win_dll("kernel32")
        qfn = find_callable(k32, "QueryFullProcessImageNameW")
        if k32 is None or qfn is None:
            return None
        handle, close_fn = _open_proc(k32, pid)
        if not handle or close_fn is None:
            return None
        try:
            u32_ptr = ctypes.POINTER(ctypes.c_uint32)
            configure_function(
                qfn,
                [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_wchar_p, u32_ptr],
                ctypes.c_int,
            )
            buf, size = ctypes.create_unicode_buffer(1024), ctypes.c_uint32(1024)
            if not qfn(handle, 0, buf, ctypes.byref(size)):
                return None
            return buf.value.rsplit("\\", 1)[-1] if buf.value else None
        finally:
            close_fn(handle)

    def is_process_alive(self, pid: int) -> bool:
        """Check whether `pid` is still active using `OpenProcess` + `GetExitCodeProcess`."""
        k32 = load_win_dll("kernel32")
        exit_fn = find_callable(k32, "GetExitCodeProcess")
        if k32 is None or exit_fn is None:
            return False
        handle, close_fn = _open_proc(k32, pid)
        if close_fn is None:
            return False
        if not handle:
            return get_last_error() != 87
        try:
            configure_function(
                exit_fn, [ctypes.c_void_p, ctypes.POINTER(ctypes.c_uint32)]
            )
            code = ctypes.c_uint32()
            return (not exit_fn(handle, ctypes.byref(code))) or code.value == 259
        finally:
            close_fn(handle)

    def enum_windows(self) -> tuple[bool, list[WindowRecord]]:
        """Enumerate all top-level Win32 windows."""
        u32 = load_win_dll("user32")
        return _enum_windows_win32(u32) if u32 is not None else (False, [])

    def query_memory_status(self) -> MemorySnapshot | None:
        """Query physical memory load and total capacity via `GlobalMemoryStatusEx`."""
        mem_fn = find_callable(load_win_dll("kernel32"), "GlobalMemoryStatusEx")
        if mem_fn is None:
            return None
        st = MemoryStatusEx(dwLength=ctypes.sizeof(MemoryStatusEx))
        if not mem_fn(ctypes.byref(st)):
            return None
        return MemorySnapshot(int(st.dwMemoryLoad), int(st.ullTotalPhys))

    def run_taskkill(self, pid: int, *, tree: bool) -> None:
        """Run `taskkill /F [/T] /PID <pid>` with a finite timeout."""
        cmd = ["taskkill", *(["/T"] if tree else []), "/F", "/PID", str(pid)]
        try:
            subprocess.run(
                cmd,
                capture_output=True,
                creationflags=NO_WINDOW_FLAG,
                check=False,
                timeout=SUBPROCESS_TIMEOUT_S,
            )
        except (OSError, subprocess.SubprocessError):
            return

    def message_box(self, title: str, message: str) -> None:
        """Display a native Win32 warning `MessageBoxW` dialog."""
        box_fn = find_callable(load_win_dll("user32"), "MessageBoxW")
        if box_fn is not None:
            box_fn(None, message, title, 0x30)


@dataclass(frozen=True, slots=True)
class WindowsHostTimings:
    """Injectable polling timings for deterministic cross-platform tests."""

    reap_attempts: int = 60
    reap_interval_s: float = 1.0
    ppt_wait_timeout_s: float = 30.0
    ppt_wait_poll_s: float = 0.25


def default_windows_app_paths() -> AppPaths:
    """Resolve Windows `AppPaths` matching `docs/contracts-v4.md`."""
    fb = str(tempfile.gettempdir())
    roaming = Path(os.environ.get("APPDATA") or fb) / APP_DIR_NAME
    local = (
        Path(os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or fb)
        / APP_DIR_NAME
    )
    return AppPaths(
        config_dir=roaming,
        data_dir=local,
        settings_file=roaming / "settings.json",
        eta_file=local / "eta-k.json",
        window_file=local / "window.json",
        update_state_file=local / "update-state.json",
        logs_dir=local / "logs",
        legacy_eta_file=roaming / "eta.json",
    )


_EXE_PATH_RE = re.compile(r"^(.*?\.(?:exe|dll))(?:\s|$)", re.IGNORECASE)


def _extract_server_executable(command_line: str) -> str:
    trimmed = command_line.strip()
    if not trimmed:
        return ""
    if trimmed.startswith('"'):
        end_quote = trimmed.find('"', 1)
        return trimmed[1:end_quote].strip() if end_quote > 1 else ""
    match = _EXE_PATH_RE.match(trimmed)
    if match is not None:
        return match.group(1).strip()
    return trimmed.split(None, 1)[0].strip()


class WindowsPlatformHost:
    """Windows implementation of `PlatformHost` using Win32 ctypes (zero `tasklist.exe`)."""

    def __init__(
        self,
        *,
        paths: AppPaths | None = None,
        backend: Win32Backend | None = None,
        timings: WindowsHostTimings | None = None,
        sleep_fn: Callable[[float], None] = time.sleep,
        monotonic_fn: Callable[[], float] = time.monotonic,
    ) -> None:
        self._paths = default_windows_app_paths() if paths is None else paths
        self._backend: Win32Backend = (
            DefaultWin32Backend() if backend is None else backend
        )
        self._timings = WindowsHostTimings() if timings is None else timings
        self._sleep = sleep_fn
        self._monotonic = monotonic_fn

    @property
    def platform_kind(self) -> PlatformKind:
        """Target platform identifier (`windows-x64`)."""
        return PlatformKind.WINDOWS

    def _is_com_server_registered(self, clsid_subkey: str) -> bool:
        """Validate `ProgID\\CLSID` resolves to a non-empty CLSID with an existing server binary."""
        clsid = (
            self._backend.registry_read_value("HKEY_CLASSES_ROOT", clsid_subkey) or ""
        ).strip()
        if not clsid:
            return False
        for server_key in ("LocalServer32", "InprocServer32"):
            raw_cmd = self._backend.registry_read_value(
                "HKEY_CLASSES_ROOT", rf"CLSID\{clsid}\{server_key}"
            )
            if not raw_cmd:
                continue
            exe_path = _extract_server_executable(raw_cmd)
            if exe_path and self._backend.file_exists(exe_path):
                return True
        return False

    @property
    def word_installed(self) -> bool:
        """Return True when `Word.Application\\CLSID` resolves to an existing Word server binary."""
        return self._is_com_server_registered(r"Word.Application\CLSID")

    def app_paths(self) -> AppPaths:
        """Return resolved Windows application persistence paths."""
        return self._paths

    def office_dependency_rows(self) -> list[DependencyRow]:
        """Inspect Windows registry CLSID entries for Word and PowerPoint."""
        specs = (
            (
                "Microsoft Word 桌面版",
                self._is_com_server_registered(r"Word.Application\CLSID"),
                "请安装并激活桌面版 Word，WPS 不能替代此引擎",
                "word",
            ),
            (
                "Microsoft PowerPoint 桌面版",
                self._backend.registry_key_exists(
                    "HKEY_CLASSES_ROOT", r"PowerPoint.Application\CLSID"
                ),
                "仅 .ppt/.pptx 需要；Word 与 PDF 不受影响",
                "ppt",
            ),
        )
        rows: list[DependencyRow] = []
        for name, ok, missing_msg, needed_for in specs:
            detail = "已注册，转换时验证可用性" if ok else missing_msg
            rows.append(
                DependencyRow(name, ok, detail, optional=True, needed_for=needed_for)
            )
        return rows

    def is_process_alive(self, pid: int) -> bool:
        """Return True if `pid` is still active on Windows."""
        return self._backend.is_process_alive(pid)

    def kill_process_tree(self, pid: int) -> None:
        """Terminate `pid` and its child process tree."""
        self._backend.run_taskkill(pid, tree=True)

    def find_word_pid(self, marker_token: str) -> int | None:
        """Locate the `WINWORD.EXE` PID owning an `OpusApp` window matching `marker_token`."""
        marker = f"wechat-workbench-{marker_token}"
        _ok, windows = self._backend.enum_windows()
        for win in windows:
            if win.class_name == "OpusApp" and marker in win.title and win.pid > 0:
                return win.pid
        return None

    def kill_word_process(self, pid: int) -> None:
        """Kill `pid` only after verifying its image name is `WINWORD.EXE`."""
        image = self._backend.query_process_image_name(pid)
        if image is not None and image.upper() == "WINWORD.EXE":
            self._backend.run_taskkill(pid, tree=False)

    def reap_word_instance(self, marker_token: str) -> None:
        """Poll for and reap a worker-owned Word `OpusApp` window matching `marker_token`."""
        for _ in range(self._timings.reap_attempts):
            pid = self.find_word_pid(marker_token)
            if pid is not None:
                self.kill_word_process(pid)
                self._sleep(self._timings.reap_interval_s)
                if self.find_word_pid(marker_token) is None:
                    return
            self._sleep(self._timings.reap_interval_s)

    def is_powerpoint_alive(self, pid: int) -> bool:
        """Return True iff `pid` is alive and its image name is `POWERPNT.EXE`."""
        if not self._backend.is_process_alive(pid):
            return False
        image = self._backend.query_process_image_name(pid)
        return image is not None and image.upper() == "POWERPNT.EXE"

    def has_visible_powerpoint_window(self, pid: int) -> bool:
        """Return True if `pid` owns a visible `PPTFrameClass` window (fail-safe True on error)."""
        completed, windows = self._backend.enum_windows()
        if not completed:
            return True
        return any(
            w.pid == pid and w.visible and w.class_name == "PPTFrameClass"
            for w in windows
        )

    def kill_powerpoint_process(self, pid: int) -> None:
        """Terminate an owned headless `POWERPNT.EXE` only when it has no visible window."""
        if not self._is_powerpoint_settled(pid):
            self._backend.run_taskkill(pid, tree=False)

    def _is_powerpoint_settled(self, pid: int) -> bool:
        return not self.is_powerpoint_alive(pid) or self.has_visible_powerpoint_window(
            pid
        )

    def _poll_powerpoint_settled(
        self, pid: int, is_cancelled: CancelPredicate, timeout_s: float
    ) -> bool:
        deadline = self._monotonic() + timeout_s
        while True:
            if is_cancelled():
                return False
            if self._is_powerpoint_settled(pid):
                return True
            if self._monotonic() >= deadline:
                return False
            self._sleep(self._timings.ppt_wait_poll_s)

    def wait_powerpoint_exit(self, pid: int, is_cancelled: CancelPredicate) -> bool:
        """Wait for a quitting PowerPoint PID; return True only once settled."""
        if self._poll_powerpoint_settled(
            pid, is_cancelled, self._timings.ppt_wait_timeout_s
        ):
            return True
        if is_cancelled():
            return False
        self.kill_powerpoint_process(pid)
        return self._poll_powerpoint_settled(
            pid, is_cancelled, min(5.0, self._timings.ppt_wait_timeout_s)
        )

    def accessible_path(self, path: Path) -> Path:
        """Prefix local or UNC Windows paths with `\\\\?\\` for long-path safety."""
        raw = str(path)
        if raw.startswith("\\\\?\\"):
            return Path(raw)
        is_win_abs = (len(raw) >= 3 and raw[1] == ":") or raw.startswith("\\\\")
        absolute = raw if is_win_abs else str(path.absolute())
        return (
            Path("\\\\?\\UNC\\" + absolute[2:])
            if absolute.startswith("\\\\")
            else Path("\\\\?\\" + absolute)
        )

    def collect_diagnostic_env_lines(self) -> list[str]:
        """Collect Word version, memory usage, WINWORD count, and resident security tools."""
        lines: list[str] = []
        cur = self._backend.registry_read_value(
            "HKEY_CLASSES_ROOT", r"Word.Application\CurVer"
        )
        if cur:
            c2r = self._backend.registry_read_value(
                "HKEY_LOCAL_MACHINE",
                r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                "VersionToReport",
            )
            lines.append(f"Word：{cur} · {c2r}" if c2r else f"Word：{cur}")
        mem = self._backend.query_memory_status()
        if mem is not None:
            lines.append(
                f"内存（生成报告时）：占用 {mem.memory_load_pct}%，共 {mem.total_phys_bytes / (2**30):.0f} GB"
            )
        names = self._backend.list_process_names()
        if names:
            lines.append(
                f"Word 进程数（生成报告时）：{sum(1 for n in names if n.lower() == 'winword.exe')}"
            )
            tools = sorted({n for n in names if RESIDENT_TOOLS_RE.match(n)})
            if tools:
                lines.append("常驻软件：" + "、".join(tools))
        return lines

    def show_alert(self, title: str, message: str) -> None:
        """Display a native Windows warning message box."""
        self._backend.message_box(title, message)


def _open_redirected_streams(k32: object) -> dict[str, object]:
    get_std = find_callable(k32, "GetStdHandle")
    get_type = find_callable(k32, "GetFileType")
    if not (get_std and get_type):
        return {}
    try:
        open_osf = find_callable(importlib.import_module("msvcrt"), "open_osfhandle")
    except ImportError:
        return {}
    if open_osf is None:
        return {}
    configure_function(get_std, res=ctypes.c_void_p)
    configure_function(get_type, [ctypes.c_void_p])
    streams: dict[str, object] = {}
    for name, hid in (("stdout", -11), ("stderr", -12)):
        handle = get_std(hid)
        if handle in (None, 0, INVALID_HANDLE_VALUE) or get_type(handle) not in (1, 3):
            continue
        try:
            fd = open_osf(handle, os.O_WRONLY)
            if isinstance(fd, int):
                streams[name] = open(
                    fd, "w", encoding="utf-8", buffering=1, closefd=False
                )
        except OSError:
            continue
    return streams


def attach_windows_console() -> bool:
    """Attach a Windows GUI process to its parent terminal with UTF-8 streams."""
    k32 = load_win_dll("kernel32")
    if k32 is None:
        return False
    streams = _open_redirected_streams(k32)
    attach_fn = find_callable(k32, "AttachConsole")
    if len(streams) < 2 and attach_fn is not None and attach_fn(-1):
        for name in ("stdout", "stderr"):
            if name not in streams:
                try:
                    streams[name] = open("CONOUT$", "w", encoding="utf-8", buffering=1)
                except OSError:
                    continue
    for name, stream in streams.items():
        setattr(sys, name, stream)
    return bool(streams)
