"""macOS PowerPoint AppleScript adapter implementing `SlideExporter`.

Implements Opus 5.6 A-3 optimizations with macro-security and ownership guards:
- 2 critical-path `osascript` calls (`ENSURE_RUNNING_SCRIPT` + `EXPORT_SCRIPT`)
  plus 1 async `CLOSE_SCRIPT` matching full sandbox path and verified PowerPoint PID+lstart.
- Aborts before opening if disabling macro security fails; enforces one deadline;
  signals readiness before starting async cleanup; validates PDF recovery on the
  caller (main) thread; retains `owner.json` whenever close or identity probe fails.
"""

from __future__ import annotations

import contextlib
import json
import os
import secrets
import shutil
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path

from report_to_wechat.adapters import ppt_mac_scripts as _sc
from report_to_wechat.adapters.pdf_pdfium import is_usable_pdf
from report_to_wechat.adapters.ppt_mac_scripts import (
    CLOSE_SCRIPT as CLOSE_SCRIPT,
    CLOSE_TIMEOUT_S as CLOSE_TIMEOUT_S,
    CONTAINER_WAIT_S as CONTAINER_WAIT_S,
    DEFAULT_CONTAINER_DIR as DEFAULT_CONTAINER_DIR,
    DIALOG_ERROR_CODES as DIALOG_ERROR_CODES,
    ENSURE_RUNNING_SCRIPT as ENSURE_RUNNING_SCRIPT,
    EXPORT_SCRIPT as EXPORT_SCRIPT,
    EXPORT_TIMEOUT_S as EXPORT_TIMEOUT_S,
    IDENTITY_PROBE_TIMEOUT_S as IDENTITY_PROBE_TIMEOUT_S,
    LAUNCH_TIMEOUT_S as LAUNCH_TIMEOUT_S,
    ORPHAN_CLEANUP_BUDGET_S as ORPHAN_CLEANUP_BUDGET_S,
    POWERPOINT_BUNDLE_ID as POWERPOINT_BUNDLE_ID,
    RECOVERY_HANDOFF_TIMEOUT_S as RECOVERY_HANDOFF_TIMEOUT_S,
    WORK_PREFIX as WORK_PREFIX,
    CloseOutcome,
    CloseReq,
    CloseScriptResult as CloseScriptResult,
    IdentityProbeResult as IdentityProbeResult,
    IdentityProbeStatus as IdentityProbeStatus,
    OsascriptError as OsascriptError,
    OsascriptRunner as OsascriptRunner,
    PdfValidator as PdfValidator,
    PidAliveChecker as PidAliveChecker,
    PowerPointFinder as PowerPointFinder,
    PowerPointIdentityProbe as PowerPointIdentityProbe,
    ProcessIdentity as ProcessIdentity,
    default_osascript_runner as default_osascript_runner,
    default_pid_alive as default_pid_alive,
    default_powerpoint_identity as default_powerpoint_identity,
    find_powerpoint_app as find_powerpoint_app,
)
from report_to_wechat.app.ports import LogCallback, SlideError, SlideExportOutcome

_ERR_BUSY = "上一次 PowerPoint 导出仍在后台清理，请稍后重试或先关闭 PowerPoint。"
_WARN_IDENTITY = "[warn] 无法核验 PowerPoint 进程身份，已跳过自动关闭与设置恢复"
_WARN_ORPHAN_BUDGET = (
    "[warn] 清理残留 PowerPoint 文稿已达时间上限，剩余记录已保留并将延后重试"
)


def _noop_log(_line: str) -> None:
    return


@dataclass(frozen=True, slots=True)
class MacExporterDeps:
    """Injectable OS collaborators for `MacAppleScriptSlideExporter`."""

    runner: OsascriptRunner = default_osascript_runner
    powerpoint_finder: PowerPointFinder = find_powerpoint_app
    pid_alive: PidAliveChecker = default_pid_alive
    pdf_validator: PdfValidator = is_usable_pdf
    ppt_identity_probe: PowerPointIdentityProbe = default_powerpoint_identity


@dataclass(slots=True)
class _BatchState:
    initialized: bool = False
    started_by_us: bool = False
    saved_security: str = "none"
    ppt_identity: ProcessIdentity | None = None


@dataclass(slots=True)
class _SessionData:
    workdir: Path | None = None
    copy_path: Path | None = None
    name: str = ""
    started: bool = False
    opened: bool = False
    security: str = "none"
    ppt_identity: ProcessIdentity | None = None


@dataclass(slots=True)
class _ExportJob:
    source: Path
    target_pdf: Path
    on_log: LogCallback
    deadline: float
    timeout_s: float
    finished: threading.Event = field(default_factory=threading.Event)
    timed_out: threading.Event = field(default_factory=threading.Event)
    recovery_done: threading.Event = field(default_factory=threading.Event)
    publish_lock: threading.Lock = field(default_factory=threading.Lock)
    pdf_at: float | None = None
    recovery: tuple[Path, str] | None = None
    recovery_accepted: bool = False
    error: BaseException | None = None


@dataclass(slots=True)
class _OrphanRound:
    deadline: float
    on_log: LogCallback
    unresponsive: set[ProcessIdentity] = field(default_factory=set)
    budget_warned: bool = False


def _write_owner(s: _SessionData) -> None:
    if s.workdir is None:
        return
    ident, path_str = s.ppt_identity, "" if s.copy_path is None else str(s.copy_path)
    data: dict[str, object] = {
        "pid": os.getpid(),
        "name": s.name,
        "path": path_str,
        "started": s.started,
        "opened": s.opened,
        "security": s.security,
        "ppt_pid": None if ident is None else ident.pid,
        "ppt_lstart": "" if ident is None else ident.lstart,
    }
    with contextlib.suppress(OSError):
        (s.workdir / "owner.json").write_text(json.dumps(data), encoding="utf-8")


def _failure_req(s: _SessionData, b: _BatchState | None) -> CloseReq:
    target = s.copy_path if s.opened else None
    if b is None or not b.initialized:
        return CloseReq(target, s.started, s.security, s.ppt_identity)
    sec = b.saved_security if s.security == "none" else s.security
    return CloseReq(
        target, s.started or b.started_by_us, sec, s.ppt_identity or b.ppt_identity
    )


class MacAppleScriptSlideExporter:
    """`SlideExporter` implementation using macOS PowerPoint + AppleScript (A-3)."""

    def __init__(
        self,
        *,
        container_dir: Path | None = None,
        deps: MacExporterDeps | None = None,
        orphan_budget_s: float = ORPHAN_CLEANUP_BUDGET_S,
    ) -> None:
        self._container = container_dir or DEFAULT_CONTAINER_DIR
        self._deps = MacExporterDeps() if deps is None else deps
        self._orphan_budget_s = orphan_budget_s
        self._cleanup_lock = threading.Lock()
        self._pending: threading.Thread | None = None
        self._batch: _BatchState | None = None

    def is_available(self) -> bool:
        """Return True when `osascript` and `Microsoft PowerPoint.app` are available."""
        has_osa = shutil.which("osascript") is not None
        return has_osa and self._deps.powerpoint_finder() is not None

    def wait_pending_cleanup(self, timeout_s: float | None = None) -> bool:
        """Wait for any background async close/rmtree or retired worker thread to finish."""
        with self._cleanup_lock:
            t = self._pending
        if t is None:
            return True
        t.join(timeout=timeout_s)
        if t.is_alive():
            return False
        with self._cleanup_lock:
            self._pending = None if self._pending is t else self._pending
        return True

    def _set_pending(self, thread: threading.Thread | None) -> None:
        with self._cleanup_lock:
            self._pending = thread

    def begin_batch_session(self) -> None:
        """Enable PowerPoint reuse across consecutive exports in the same batch."""
        self._batch = _BatchState()

    def close_batch_session(self, *, on_log: LogCallback = _noop_log) -> None:
        """Await pending async cleanup, then quit owned PowerPoint or restore security."""
        self.wait_pending_cleanup()
        b, self._batch = self._batch, None
        if b is not None and b.initialized:
            req = CloseReq(None, b.started_by_us, b.saved_security, b.ppt_identity)
            self._close_ppt(req, on_log)

    def _close_ppt(
        self,
        req: CloseReq,
        log: LogCallback,
        *,
        timeout_s: float = CLOSE_TIMEOUT_S,
        probe: IdentityProbeResult | None = None,
    ) -> CloseOutcome:
        cur = self._deps.ppt_identity_probe() if probe is None else probe
        if cur.status is IdentityProbeStatus.NOT_RUNNING:
            return CloseOutcome.OK
        if (
            cur.status is IdentityProbeStatus.UNKNOWN
            or cur.identity is None
            or req.identity is None
        ):
            if _sc.is_noop_close_req(req):
                return CloseOutcome.OK
            log(_WARN_IDENTITY)
            return CloseOutcome.FAILED
        if cur.identity != req.identity:
            return CloseOutcome.OK
        return self._run_close_script(req, log, timeout_s=timeout_s)

    def _run_close_script(
        self, req: CloseReq, log: LogCallback, *, timeout_s: float
    ) -> CloseOutcome:
        p = "" if req.target_path is None else str(req.target_path)
        name = "" if req.target_path is None else req.target_path.name
        args = [p, "1" if req.started else "0", req.security, name]
        try:
            reply = self._deps.runner(CLOSE_SCRIPT, args, timeout_s)
        except (OsascriptError, OSError, RuntimeError) as exc:
            return _sc.interpret_close_exception(exc, log)
        return _sc.interpret_close_reply(req, reply, log)

    def cleanup_orphans(self, *, on_log: LogCallback = _noop_log) -> None:
        """Clean up dead-worker sandbox temp dirs within one shared short deadline."""
        rnd = _OrphanRound(time.monotonic() + self._orphan_budget_s, on_log)
        with contextlib.suppress(OSError):
            for wd in sorted((self._container / "tmp").glob(WORK_PREFIX + "*")):
                self._cleanup_orphan(wd, rnd)

    def _cleanup_orphan(self, workdir: Path, rnd: _OrphanRound) -> None:
        owner = _sc.read_owner_record(workdir)
        if owner is None:
            return
        pid = owner.get("pid")
        if (
            not isinstance(pid, int)
            or isinstance(pid, bool)
            or self._deps.pid_alive(pid)
        ):
            return
        may_remove, req = _sc.orphan_close_req(workdir, owner, rnd.on_log)
        if not may_remove:
            return
        if req is None:
            _sc.rmtree_quiet(workdir)
            return
        self._close_orphan_req(workdir, req, rnd)

    def _probe_identity(
        self, *, timeout_s: float = IDENTITY_PROBE_TIMEOUT_S
    ) -> IdentityProbeResult:
        if self._deps.ppt_identity_probe is default_powerpoint_identity:
            return default_powerpoint_identity(timeout_s=timeout_s)
        return self._deps.ppt_identity_probe()

    def _warn_orphan_budget(self, rnd: _OrphanRound) -> None:
        if not rnd.budget_warned:
            rnd.on_log(_WARN_ORPHAN_BUDGET)
            rnd.budget_warned = True

    def _finish_unmatched_orphan(
        self, workdir: Path, req: CloseReq, cur: IdentityProbeResult, rnd: _OrphanRound
    ) -> None:
        if (
            cur.status is IdentityProbeStatus.UNKNOWN
            and time.monotonic() >= rnd.deadline
        ):
            self._warn_orphan_budget(rnd)
            return
        if self._close_ppt(req, rnd.on_log, probe=cur) is CloseOutcome.OK:
            _sc.rmtree_quiet(workdir)

    def _close_orphan_req(
        self, workdir: Path, req: CloseReq, rnd: _OrphanRound
    ) -> None:
        rem = rnd.deadline - time.monotonic()
        if rem <= 0:
            self._warn_orphan_budget(rnd)
            return
        cur = self._probe_identity(timeout_s=min(IDENTITY_PROBE_TIMEOUT_S, rem))
        ident = cur.identity if cur.status is IdentityProbeStatus.RUNNING else None
        if ident is None or req.identity != ident:
            self._finish_unmatched_orphan(workdir, req, cur, rnd)
            return
        if ident in rnd.unresponsive:
            return
        rem = rnd.deadline - time.monotonic()
        if rem <= 0:
            self._warn_orphan_budget(rnd)
            return
        outcome = self._close_ppt(
            req, rnd.on_log, timeout_s=min(CLOSE_TIMEOUT_S, rem), probe=cur
        )
        if outcome is CloseOutcome.OK:
            _sc.rmtree_quiet(workdir)
        elif outcome is CloseOutcome.UNRESPONSIVE:
            rnd.unresponsive.add(ident)

    def _rem(self, job: _ExportJob, cap_s: float) -> float:
        rem = job.deadline - time.monotonic()
        if job.timed_out.is_set() or rem <= 0:
            raise _sc.timeout_slide_error(job.timeout_s)
        return min(cap_s, rem)

    def _wait_container(self, job: _ExportJob) -> None:
        limit = time.monotonic() + self._rem(job, CONTAINER_WAIT_S)
        while not self._container.is_dir() and time.monotonic() < limit:
            if job.timed_out.is_set():
                raise _sc.timeout_slide_error(job.timeout_s)
            time.sleep(0.5)
        if not self._container.is_dir():
            raise SlideError(f"{_sc.NO_PPT_PREFIX}PowerPoint 的沙盒目录不存在")

    def _running_identity(self) -> ProcessIdentity | None:
        probe = self._deps.ppt_identity_probe()
        return probe.identity if probe.status is IdentityProbeStatus.RUNNING else None

    def _ensure_ppt(self, s: _SessionData, job: _ExportJob) -> None:
        b = self._batch
        if b is not None and b.initialized:
            cur_id = self._running_identity()
            if b.ppt_identity is not None and cur_id == b.ppt_identity:
                s.started, s.security = b.started_by_us, b.saved_security
                s.ppt_identity = b.ppt_identity
                return
            self._batch = _BatchState()
        try:
            reply = self._deps.runner(
                ENSURE_RUNNING_SCRIPT, [], self._rem(job, LAUNCH_TIMEOUT_S)
            )
        except OsascriptError as exc:
            raise _sc.describe_mac_error("start", str(exc)) from exc
        state, _, sec = reply.partition("|")
        s.started, s.security = state.strip() == "started", _sc.norm_security(sec)
        s.ppt_identity = self._running_identity()
        if self._batch is not None:
            self._batch = _BatchState(True, s.started, s.security, s.ppt_identity)

    def _prepare_copy(self, source: Path, s: _SessionData) -> tuple[Path, Path]:
        tok = secrets.token_hex(6)
        wd = self._container / "tmp" / f"{WORK_PREFIX}{tok}"
        wd.mkdir(parents=True)
        s.workdir, s.name = wd, f"wechat-{tok}{source.suffix.lower()}"
        s.copy_path = wd / s.name
        _write_owner(s)
        shutil.copyfile(source, s.copy_path)
        return s.copy_path, wd / f"wechat-{tok}.pdf"

    def _invoke_export(
        self, cp: Path, pdf: Path, s: _SessionData, job: _ExportJob
    ) -> str | None:
        s.opened = True
        _write_owner(s)
        args = [str(cp), str(pdf), s.name]
        try:
            t_s = self._rem(job, EXPORT_TIMEOUT_S)
            reply = self._deps.runner(EXPORT_SCRIPT, args, t_s)
        except OsascriptError as exc:
            cleaned, s.security = _sc.strip_sec_prefix(str(exc), s.security)
            if "security: " in cleaned:
                s.opened = False
            _write_owner(s)
            if s.opened and pdf.is_file() and pdf.stat().st_size > 0:
                return cleaned
            raise _sc.describe_mac_error("export", cleaned) from exc
        ext = _sc.norm_security(reply)
        if ext != "none":
            s.security = ext
            if self._batch is not None:
                self._batch.saved_security = ext
            _write_owner(s)
        return None

    def _run_cleanup(self, s: _SessionData, *, keep: bool, log: LogCallback) -> None:
        need = s.opened or (s.started and not keep)
        target = s.copy_path if s.opened else None
        sec = "none" if keep else s.security
        req = CloseReq(target, s.started and not keep, sec, s.ppt_identity)
        if not need or self._close_ppt(req, log) is CloseOutcome.OK:
            _sc.rmtree_quiet(s.workdir)

    def _publish(self, pdf: Path, s: _SessionData, job: _ExportJob) -> None:
        keep, fallback = self._batch is not None, False
        with job.publish_lock:
            if job.timed_out.is_set() or time.monotonic() > job.deadline:
                raise _sc.timeout_slide_error(job.timeout_s)
            shutil.copyfile(pdf, job.target_pdf)
            job.pdf_at = time.monotonic()

            def _cleanup() -> None:
                job.finished.wait()
                self._run_cleanup(s, keep=keep, log=job.on_log)

            t = threading.Thread(target=_cleanup, daemon=True)
            self._set_pending(t)
            try:
                t.start()
            except RuntimeError as exc:
                self._set_pending(None)
                job.on_log(
                    f"[warn] 无法启动 PowerPoint 后台清理线程，已改为同步清理：{exc}"
                )
                fallback = True
            job.finished.set()
        if fallback:
            self._run_cleanup(s, keep=keep, log=job.on_log)

    def _handle_failure(self, s: _SessionData, log: LogCallback) -> None:
        b, self._batch = self._batch, None
        req = _failure_req(s, b)
        if _sc.is_noop_close_req(req) or self._close_ppt(req, log) is CloseOutcome.OK:
            _sc.rmtree_quiet(s.workdir)

    def _handoff_recovery(
        self, pdf: Path, msg: str, s: _SessionData, job: _ExportJob
    ) -> None:
        with job.publish_lock:
            if job.timed_out.is_set() or time.monotonic() > job.deadline:
                raise _sc.timeout_slide_error(job.timeout_s)
            job.recovery = (pdf, msg)
            self._set_pending(threading.current_thread())
            job.finished.set()
        job.recovery_done.wait(RECOVERY_HANDOFF_TIMEOUT_S)
        if job.recovery_accepted and not job.timed_out.is_set():
            self._run_cleanup(s, keep=self._batch is not None, log=job.on_log)
        else:
            self._handle_failure(s, job.on_log)

    def _run_worker(self, job: _ExportJob) -> None:
        s = _SessionData()
        try:
            self.cleanup_orphans(on_log=job.on_log)
            if self._deps.powerpoint_finder() is None:
                raise SlideError(f"{_sc.NO_PPT_PREFIX}未安装 Microsoft PowerPoint.app")
            self._ensure_ppt(s, job)
            self._wait_container(job)
            copy_p, pdf_p = self._prepare_copy(job.source, s)
            rec_msg = self._invoke_export(copy_p, pdf_p, s, job)
            if rec_msg is not None:
                self._handoff_recovery(pdf_p, rec_msg, s, job)
                return
            if not pdf_p.is_file() or pdf_p.stat().st_size == 0:
                raise SlideError("PowerPoint 没有导出 PDF。")
            self._publish(pdf_p, s, job)
        except BaseException as exc:  # noqa: BLE001 — forward exact error to caller
            job.error = exc
            self._handle_failure(s, job.on_log)
        finally:
            job.finished.set()

    def _complete_recovery(
        self, job: _ExportJob, rec: tuple[Path, str]
    ) -> SlideExportOutcome:
        pdf_p, msg = rec
        if not self._deps.pdf_validator(pdf_p):
            job.recovery_done.set()
            self.wait_pending_cleanup(timeout_s=CLOSE_TIMEOUT_S)
            raise _sc.describe_mac_error("export", msg)
        shutil.copyfile(pdf_p, job.target_pdf)
        job.pdf_at = time.monotonic()
        warn = f"[warn] PowerPoint 导出时报错，但 PDF 已写出，已继续转换：{msg}"
        job.on_log(warn)
        job.recovery_accepted = True
        job.recovery_done.set()
        return SlideExportOutcome(job.target_pdf, job.pdf_at, warnings=(warn,))

    def export_to_pdf(
        self,
        source: Path,
        target_pdf: Path,
        *,
        on_log: LogCallback = _noop_log,
        timeout_s: float = 300.0,
    ) -> SlideExportOutcome:
        """Export `.ppt`/`.pptx` to PDF via macOS PowerPoint within `timeout_s`."""
        deadline = time.monotonic() + timeout_s
        if not self.wait_pending_cleanup(timeout_s=timeout_s):
            raise SlideError(_ERR_BUSY)
        rem = deadline - time.monotonic()
        if rem <= 0:
            raise _sc.timeout_slide_error(timeout_s)
        job = _ExportJob(source, target_pdf, on_log, deadline, timeout_s)
        worker = threading.Thread(target=self._run_worker, args=(job,), daemon=True)
        worker.start()
        if not job.finished.wait(rem):
            with job.publish_lock:
                if not job.finished.is_set():
                    job.timed_out.set()
                    job.recovery_done.set()
                    self._set_pending(worker)
                    raise _sc.timeout_slide_error(timeout_s)
        if job.recovery is not None:
            return self._complete_recovery(job, job.recovery)
        if job.error is not None:
            raise job.error
        return SlideExportOutcome(target_pdf, job.pdf_at or time.monotonic())
