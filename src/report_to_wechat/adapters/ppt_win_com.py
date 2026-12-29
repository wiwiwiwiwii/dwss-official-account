"""Windows PowerPoint COM adapter implementing `SlideExporter` with batch reuse.

Safe to import and unit-test on macOS via typed `WinComBackend` fakes. Never
inspects `sys.platform` and avoids spawning `tasklist.exe` by querying Win32
`CreateToolhelp32Snapshot` directly with typed ctypes signatures.
"""

from __future__ import annotations

import ctypes
import importlib
import os
import queue
import threading
import time
from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from types import TracebackType
from typing import Protocol, cast, runtime_checkable

from report_to_wechat.adapters.ppt_win_open import ComPowerPointApp, open_repaired
from report_to_wechat.app.ports import LogCallback, SlideError, SlideExportOutcome

EXPORT_TIMEOUT_S, CLOSE_GRACE_S, POLL_INTERVAL_S = 300.0, 30.0, 0.5
_PP_SAVE_AS_PDF, _MSO_SEC_OFF, _PP_ALERTS_NONE = 32, 3, 1
_TH32CS_SNAPPROCESS, _ERR_NO_MORE, _PPT_EXE = 0x00000002, 18, "POWERPNT.EXE"
_INVALID_HANDLE = ctypes.c_void_p(-1).value
_WIN32_ERRORS = (OSError, RuntimeError, ValueError, TypeError, AttributeError)
_U32, _VP, _I32 = ctypes.c_uint32, ctypes.c_void_p, ctypes.c_int
_U32_PTR = ctypes.POINTER(_U32)
_ERR_MACRO = "无法禁用 PowerPoint 宏安全设置，已停止打开文件"
_ERR_RETIRED = "上一次 PowerPoint 导出仍在后台清理，请稍后重试或先关闭 PowerPoint。"
_ERR_TIMEOUT = "PowerPoint 导出超过 {} 分钟仍未完成，已放弃：可能弹出了看不见的对话框（如打开密码、修复提示），请在 PowerPoint 里打开这份文件确认后另存一份再转换。"
_WARN_GRACE = "[warn] PowerPoint 已导出 PDF，但没能正常关闭文稿，已继续转换"


def _noop_log(_line: str) -> None:
    return


class WinComBackend(Protocol):
    """Injectable boundary around `pythoncom` and `win32com.client`."""

    def is_available(self) -> bool: ...
    def co_initialize(self) -> None: ...
    def co_uninitialize(self) -> None: ...
    def dispatch_powerpoint(self) -> ComPowerPointApp: ...


PidLister = Callable[[], set[int] | None]
VisibleWindowChecker = Callable[[int], bool]
_ClosedCb = Callable[["BatchPowerPointSession"], None]


@runtime_checkable
class _Call(Protocol):
    def __call__(self, *_args: object, **_kwargs: object) -> object: ...


@runtime_checkable
class _CtypesFn(Protocol):
    argtypes: Sequence[object] | None
    restype: object | None

    def __call__(self, *_args: object, **_kwargs: object) -> object: ...


class _ProcessEntry32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", _U32),
        ("cntUsage", _U32),
        ("th32ProcessID", _U32),
        ("th32DefaultHeapID", ctypes.c_size_t),
        ("th32ModuleID", _U32),
        ("cntThreads", _U32),
        ("th32ParentProcessID", _U32),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", _U32),
        ("szExeFile", ctypes.c_wchar * 260),
    ]


_ENT_PTR = ctypes.POINTER(_ProcessEntry32W)


def _win_dll(name: str) -> object | None:
    fac = ctypes.__dict__.get("WinDLL")
    try:
        return fac(name, use_last_error=True) if isinstance(fac, _Call) else None
    except OSError:
        return None


def _last_error() -> int:
    get = ctypes.__dict__.get("get_last_error")
    return int(code) if isinstance(get, _Call) and isinstance(code := get(), int) else 0


def _fn(dll: object, name: str, args: Sequence[object], res: object) -> _Call | None:
    cand: object = getattr(dll, name, None)
    if not isinstance(cand, _Call):
        return None
    if isinstance(cand, _CtypesFn):
        cand.argtypes, cand.restype = list(args), res
    return cand


def _ppt_session_pid(s_fn: _Call, ent: _ProcessEntry32W, sid: int) -> int:
    if ent.szExeFile.upper() != _PPT_EXE:
        return 0
    psid = _U32()
    if not s_fn(ent.th32ProcessID, ctypes.byref(psid)):
        return -1
    return int(ent.th32ProcessID) if int(psid.value) == sid else 0


def _collect_pids(k32: object, snap: object, s_fn: _Call, sid: int) -> set[int] | None:
    f_fn = _fn(k32, "Process32FirstW", [_VP, _ENT_PTR], _I32)
    n_fn = _fn(k32, "Process32NextW", [_VP, _ENT_PTR], _I32)
    c_fn = _fn(k32, "CloseHandle", [_VP], _I32)
    if not (f_fn and n_fn and c_fn):
        return None
    pids: set[int] = set()
    try:
        ent = _ProcessEntry32W(dwSize=ctypes.sizeof(_ProcessEntry32W))
        if not f_fn(snap, ctypes.byref(ent)):
            return None
        while True:
            pid = _ppt_session_pid(s_fn, ent, sid)
            if pid < 0:
                return None
            if pid > 0:
                pids.add(pid)
            if not n_fn(snap, ctypes.byref(ent)):
                return pids if _last_error() == _ERR_NO_MORE else None
    finally:
        c_fn(snap)


def powerpoint_pids() -> set[int] | None:
    """List `POWERPNT.EXE` PIDs in the current Windows session, or None on error."""
    k32 = _win_dll("kernel32")
    s_fn = _fn(k32, "ProcessIdToSessionId", [_U32, _U32_PTR], _I32)
    snap_fn = _fn(k32, "CreateToolhelp32Snapshot", [_U32, _U32], _VP)
    if k32 is None or s_fn is None or snap_fn is None:
        return None
    try:
        cur = _U32()
        if not s_fn(os.getpid(), ctypes.byref(cur)):
            return None
        snap = snap_fn(_TH32CS_SNAPPROCESS, 0)
        if snap in (None, 0, _INVALID_HANDLE):
            return None
        return _collect_pids(k32, snap, s_fn, int(cur.value))
    except _WIN32_ERRORS:
        return None


def has_visible_window(pid: int) -> bool:
    """Return True when `pid` owns any visible window or visibility is uncertain."""
    u32, wf = _win_dll("user32"), ctypes.__dict__.get("WINFUNCTYPE")
    vis = _fn(u32, "IsWindowVisible", [_VP], _I32)
    gpid = _fn(u32, "GetWindowThreadProcessId", [_VP, _U32_PTR], _U32)
    if u32 is None or not isinstance(wf, _Call) or not (vis and gpid):
        return True
    found, failed = False, False

    def _on_win(hwnd: int, _lp: int) -> int:
        nonlocal found, failed
        if not vis(hwnd):
            return 1
        owner = _U32()
        if not gpid(hwnd, ctypes.byref(owner)):
            failed = True
            return 0
        found = int(owner.value) == pid
        return 0 if found else 1

    try:
        cb_t = wf(_I32, _VP, _VP)
        enum = _fn(u32, "EnumWindows", [cb_t, _VP], _I32)
        if not isinstance(cb_t, _Call) or enum is None:
            return True
        ok = bool(enum(cb_t(_on_win), 0))
    except _WIN32_ERRORS:
        return True
    return found or failed or not ok


class _PyWin32Backend:
    """Production `WinComBackend` backed by `pythoncom`, `win32com`, and `winreg`."""

    def is_available(self) -> bool:
        if _win_dll("kernel32") is None:
            return False
        try:
            for mod in ("pythoncom", "win32com.client"):
                importlib.import_module(mod)
            wr = importlib.import_module("winreg")
            wr.OpenKey(wr.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID").Close()
            return True
        except (ImportError, OSError, AttributeError):
            return False

    def co_initialize(self) -> None:
        try:
            importlib.import_module("pythoncom").CoInitialize()
        except ImportError as exc:
            raise SlideError(f"缺少 pywin32，无法调用 PowerPoint：{exc}") from exc

    def co_uninitialize(self) -> None:
        try:
            importlib.import_module("pythoncom").CoUninitialize()
        except (ImportError, OSError, RuntimeError):
            return

    def dispatch_powerpoint(self) -> ComPowerPointApp:
        try:
            client = importlib.import_module("win32com.client")
        except ImportError as exc:
            raise SlideError(f"缺少 pywin32，无法调用 PowerPoint：{exc}") from exc
        try:
            return cast(ComPowerPointApp, client.DispatchEx("PowerPoint.Application"))
        except Exception as exc:  # noqa: BLE001 — pywin32 raises dynamic com_error
            msg = f"没有找到可用的 Microsoft PowerPoint 桌面版（.ppt/.pptx 需要；PDF 不需要）：{exc}"
            raise SlideError(msg) from exc


@dataclass(slots=True)
class _AppLease:
    app: ComPowerPointApp
    started_by_us: bool
    ppt_pid: int | None
    saved_settings: dict[str, int] = field(default_factory=dict)


@dataclass(slots=True)
class _ExportState:
    on_log: LogCallback = _noop_log
    pdf_at: float | None = None
    ppt_pid: int | None = None
    ppt_quit: bool = False
    warnings: list[str] = field(default_factory=list)
    error: BaseException | None = None

    def warn(self, msg: str) -> None:
        self.warnings.append(msg)
        self.on_log(msg)


def _disable_macros(app: ComPowerPointApp) -> int:
    try:
        orig = int(app.AutomationSecurity)
        app.AutomationSecurity = _MSO_SEC_OFF
        return orig
    except Exception as exc:  # noqa: BLE001 — macro disable failure must abort
        raise SlideError(f"{_ERR_MACRO}：{exc}") from exc


def _apply_settings(app: ComPowerPointApp, warn: LogCallback) -> dict[str, int]:
    saved = {"AutomationSecurity": _disable_macros(app)}
    try:
        saved["DisplayAlerts"] = int(app.DisplayAlerts)
        app.DisplayAlerts = _PP_ALERTS_NONE
    except Exception as exc:  # noqa: BLE001 — DisplayAlerts is fail-soft
        warn(f"[warn] 设置 PowerPoint DisplayAlerts 失败：{exc}")
    return saved


def _restore_settings(
    app: ComPowerPointApp, saved: dict[str, int], w: LogCallback
) -> None:
    for name, val in saved.items():
        try:
            setattr(app, name, val)
        except Exception as exc:  # noqa: BLE001 — report setting restore failure
            w(f"[warn] 恢复 PowerPoint 设置 {name} 失败：{exc}")


def _timeout_err(timeout_s: float) -> SlideError:
    return SlideError(_ERR_TIMEOUT.format(max(1, int(timeout_s) // 60)))


def _check_active(cmd: _BatchExportCmd) -> None:
    if cmd.abandoned.is_set() or time.monotonic() >= cmd.deadline:
        raise _timeout_err(cmd.timeout_s)


def _export_pres(app: ComPowerPointApp, cmd: _BatchExportCmd) -> bool:
    _disable_macros(app)
    pres, repaired, close_ok, st = None, False, True, cmd.state
    try:
        _check_active(cmd)
        try:
            pres = app.Presentations.Open(str(cmd.source), -1, 0, 0)
        except Exception as exc:  # noqa: BLE001 — COM Open raises com_error
            _check_active(cmd)
            pres = open_repaired(
                app, cmd.source, exc, before_invoke=lambda: _check_active(cmd)
            )
            repaired = True
        _check_active(cmd)
        try:
            pres.SaveAs(str(cmd.target_pdf), _PP_SAVE_AS_PDF)
        except Exception as exc:  # noqa: BLE001 — COM SaveAs raises com_error
            raise SlideError(f"PowerPoint 未能把这份文件另存为 PDF：{exc}") from exc
        if not cmd.target_pdf.is_file() or cmd.target_pdf.stat().st_size == 0:
            raise SlideError("PowerPoint 没有导出 PDF。")
        st.pdf_at = time.monotonic()
        if repaired:
            st.warn("[warn] PowerPoint 常规打开失败，已启用修复模式打开并导出 PDF")
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception as exc:  # noqa: BLE001 — fail-soft close with warning
                st.warn(f"[warn] 关闭 PowerPoint 文稿时出错：{exc}")
                close_ok = False
    return close_ok


def _wait_export(cmd: _BatchExportCmd, g_s: float) -> None:
    st = cmd.state
    while not cmd.finished.wait(POLL_INTERVAL_S):
        if st.pdf_at is not None and time.monotonic() - st.pdf_at > g_s:
            st.warn(_WARN_GRACE)
            return
        if st.pdf_at is None and time.monotonic() > cmd.deadline:
            raise _timeout_err(cmd.timeout_s)
    if st.error is not None:
        raise st.error


@dataclass(slots=True)
class _BatchExportCmd:
    source: Path
    target_pdf: Path
    finished: threading.Event
    state: _ExportState
    deadline: float
    timeout_s: float
    keep_alive: bool = True
    abandoned: threading.Event = field(default_factory=threading.Event)


_BatchCmd = _BatchExportCmd | tuple[LogCallback, threading.Event]


class BatchPowerPointSession:
    """Reusable STA-pinned PowerPoint COM session across consecutive batch files."""

    def __init__(
        self,
        *,
        backend: WinComBackend,
        list_pids: PidLister,
        check_visible: VisibleWindowChecker,
        close_grace_s: float = CLOSE_GRACE_S,
        on_closed: _ClosedCb | None = None,
    ) -> None:
        self._backend, self._list_pids = backend, list_pids
        self._check_vis, self._grace = check_visible, close_grace_s
        self._on_closed, self._lock = on_closed, threading.Lock()
        self._commands: queue.Queue[_BatchCmd] | None = None
        self._thread: threading.Thread | None = None
        self._retired: threading.Thread | None = None
        self._last_log: LogCallback = _noop_log
        self._closed = False

    def __enter__(self) -> BatchPowerPointSession:
        return self

    def __exit__(self, _t: object, _v: object, _tb: TracebackType | None) -> None:
        self.close()

    def _can_quit(self, lease: _AppLease, warn: LogCallback) -> bool:
        pid = lease.ppt_pid
        if not lease.started_by_us or (pid is not None and self._check_vis(pid)):
            return False
        try:
            return int(lease.app.Presentations.Count) == 0
        except Exception as exc:  # noqa: BLE001 — COM Count failure vetoes Quit
            warn(f"[warn] 读取 PowerPoint 已打开文稿数量失败，已保留 PowerPoint：{exc}")
            return False

    def _release(self, lease: _AppLease, log: LogCallback, warn: LogCallback) -> bool:
        quit_sent = False
        if self._can_quit(lease, warn):
            try:
                lease.app.Quit()
                quit_sent = True
                log("[pptquit]")
            except Exception as exc:  # noqa: BLE001 — Quit failure is fail-soft
                warn(f"[warn] 退出 PowerPoint 时出错：{exc}")
        if not quit_sent:
            _restore_settings(lease.app, lease.saved_settings, warn)
        return quit_sent

    def _acquire_ppt(self, st: _ExportState) -> _AppLease:
        before, app = self._list_pids(), self._backend.dispatch_powerpoint()
        fresh = self._list_pids() if before == set() else None
        started = fresh is not None and len(fresh) == 1
        ppt_pid = next(iter(fresh)) if started and fresh is not None else None
        if ppt_pid is not None:
            st.on_log(f"[pptpid] {ppt_pid}")
        lease = _AppLease(app, started, ppt_pid)
        try:
            lease.saved_settings = _apply_settings(app, st.warn)
        except BaseException:
            self._release(lease, st.on_log, st.warn)
            raise
        return lease

    def _join_retired(self, wait_s: float, *, raise_if_alive: bool) -> None:
        with self._lock:
            retired = self._retired
        if retired is None:
            return
        retired.join(timeout=wait_s)
        if retired.is_alive() and raise_if_alive:
            raise SlideError(_ERR_RETIRED)
        if not retired.is_alive():
            with self._lock:
                self._retired = None if self._retired is retired else self._retired

    def _ensure_queue(self, timeout_s: float) -> queue.Queue[_BatchCmd]:
        self._join_retired(min(timeout_s, self._grace), raise_if_alive=True)
        with self._lock:
            if not (self._commands and self._thread and self._thread.is_alive()):
                q: queue.Queue[_BatchCmd] = queue.Queue()
                t = threading.Thread(target=self._sta_loop, args=(q,), daemon=True)
                t.start()
                self._commands, self._thread = q, t
            return self._commands

    def _unbind(self, q: queue.Queue[_BatchCmd]) -> None:
        with self._lock:
            if self._commands is q:
                self._commands, self._thread = None, None

    def _finish_close(
        self, lease: _AppLease | None, log: LogCallback, done: threading.Event
    ) -> None:
        try:
            if lease is not None:
                self._release(lease, log, log)
        finally:
            done.set()

    def _init_sta(self, cmd: _BatchExportCmd, q: queue.Queue[_BatchCmd]) -> bool:
        try:
            self._backend.co_initialize()
            return True
        except BaseException as exc:  # noqa: BLE001 — forward init error
            cmd.state.error = exc
            self._unbind(q)
            cmd.finished.set()
            return False

    def _sta_loop(self, q: queue.Queue[_BatchCmd]) -> None:
        lease, inited = None, False
        try:
            while True:
                cmd = q.get()
                if isinstance(cmd, tuple):
                    self._finish_close(lease, cmd[0], cmd[1])
                    return
                if not inited and not self._init_sta(cmd, q):
                    return
                inited = True
                lease, keep = self._handle_export(lease, cmd, q)
                if not keep:
                    return
        finally:
            self._unbind(q)
            if inited:
                self._backend.co_uninitialize()

    def _handle_export(
        self, lease: _AppLease | None, cmd: _BatchExportCmd, q: queue.Queue[_BatchCmd]
    ) -> tuple[_AppLease | None, bool]:
        release, st = not cmd.keep_alive, cmd.state
        try:
            lease = self._acquire_ppt(st) if lease is None else lease
            st.ppt_pid = lease.ppt_pid
            ok = _export_pres(lease.app, cmd)
            release = release or not ok or cmd.abandoned.is_set()
            return (None, False) if release else (lease, True)
        except BaseException as exc:  # noqa: BLE001 — forward exact error to caller
            st.error, release = exc, True
            return None, False
        finally:
            if release:
                if lease is not None:
                    st.ppt_quit = self._release(lease, st.on_log, st.warn)
                self._unbind(q)
            cmd.finished.set()

    def export_to_pdf(
        self, source: Path, target_pdf: Path, *, on_log: LogCallback, timeout_s: float
    ) -> SlideExportOutcome:
        """Export one file on the shared STA session, keeping PowerPoint alive."""
        return self._run(source, target_pdf, on_log, timeout_s, keep_alive=True)

    def _run(
        self, src: Path, pdf: Path, log: LogCallback, t_s: float, *, keep_alive: bool
    ) -> SlideExportOutcome:
        if self._closed:
            raise SlideError("PowerPoint 批处理会话已关闭。")
        if keep_alive and log is not _noop_log:
            self._last_log = log
        st, ev = _ExportState(on_log=log), threading.Event()
        cmd = _BatchExportCmd(src, pdf, ev, st, time.monotonic() + t_s, t_s, keep_alive)
        self._ensure_queue(t_s).put(cmd)
        try:
            _wait_export(cmd, self._grace)
        except BaseException:
            self._teardown_and_detach(cmd)
            raise
        if not ev.is_set():
            self._teardown_and_detach(cmd)
        ts, warns = st.pdf_at or time.monotonic(), tuple(st.warnings)
        return SlideExportOutcome(pdf, ts, st.ppt_pid, st.ppt_quit, warns)

    def _teardown_and_detach(self, cmd: _BatchExportCmd) -> None:
        cmd.abandoned.set()
        with self._lock:
            old_q, old_t = self._commands, self._thread
            self._commands, self._thread = None, None
            self._retired = old_t if (old_t and old_t.is_alive()) else self._retired
        if old_q is not None:
            old_q.put((cmd.state.on_log, threading.Event()))

    def close(self, *, on_log: LogCallback | None = None) -> None:
        """Quit an owned headless PowerPoint instance or restore shared settings."""
        log = self._last_log if on_log is None else on_log
        with self._lock:
            self._closed, cmd_q = True, self._commands
            self._commands, self._thread = None, None
        if self._on_closed is not None:
            self._on_closed(self)
        if cmd_q is not None:
            done = threading.Event()
            cmd_q.put((log, done))
            done.wait(self._grace)
        self._join_retired(self._grace, raise_if_alive=False)


class WinComSlideExporter:
    """`SlideExporter` implementation using Windows PowerPoint COM automation."""

    def __init__(
        self,
        *,
        backend: WinComBackend | None = None,
        pid_lister: PidLister | None = None,
        visible_window_checker: VisibleWindowChecker | None = None,
        close_grace_s: float = CLOSE_GRACE_S,
    ) -> None:
        self._backend: WinComBackend = backend or _PyWin32Backend()
        self._list_pids: PidLister = pid_lister or powerpoint_pids
        self._check_vis = visible_window_checker or has_visible_window
        self._grace = close_grace_s
        self._batch: BatchPowerPointSession | None = None
        self._standalone: BatchPowerPointSession | None = None

    def _clear_batch(self, session: BatchPowerPointSession) -> None:
        self._batch = None if self._batch is session else self._batch

    def _new_session(self, cb: _ClosedCb | None = None) -> BatchPowerPointSession:
        return BatchPowerPointSession(
            backend=self._backend,
            list_pids=self._list_pids,
            check_visible=self._check_vis,
            close_grace_s=self._grace,
            on_closed=cb,
        )

    def is_available(self) -> bool:
        """Return True when desktop PowerPoint COM is registered and reachable."""
        return self._backend.is_available()

    def begin_batch_session(self) -> BatchPowerPointSession:
        """Start reusing a single PowerPoint instance across consecutive exports."""
        self._batch = self._batch or self._new_session(self._clear_batch)
        return self._batch

    def close_batch_session(self, *, on_log: LogCallback | None = None) -> None:
        """Close any active batch PowerPoint session and quit owned instances."""
        for session in (self._batch, self._standalone):
            if session is not None:
                session.close(on_log=on_log)
        self._batch, self._standalone = None, None

    def export_to_pdf(
        self,
        source: Path,
        target_pdf: Path,
        *,
        on_log: LogCallback = _noop_log,
        timeout_s: float = EXPORT_TIMEOUT_S,
    ) -> SlideExportOutcome:
        """Export `.ppt`/`.pptx` to PDF via PowerPoint COM within `timeout_s`."""
        sess = self._batch
        if sess is not None:
            return sess._run(source, target_pdf, on_log, timeout_s, keep_alive=True)
        sess = self._standalone = self._standalone or self._new_session()
        return sess._run(source, target_pdf, on_log, timeout_s, keep_alive=False)

    def cleanup_orphans(self, *, on_log: LogCallback | None = None) -> None:
        """Close any lingering batch PowerPoint session owned by this exporter."""
        self.close_batch_session(on_log=on_log)
