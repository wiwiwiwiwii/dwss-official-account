"""Core `Workbench` application service orchestrating jobs, settings, uploads, and health."""

from __future__ import annotations

import secrets
import shutil
import subprocess
import threading
import time
from collections.abc import Callable, Mapping
from pathlib import Path
from typing import Protocol, runtime_checkable

from report_to_wechat.app.dependency_installer import InstallCallbacks, install_packages
from report_to_wechat.app.ports import PlatformHost, PlatformKind
from report_to_wechat.app.workbench import job_reports
from report_to_wechat.app.workbench.environment import (
    JobBatchPolicy,
    build_title_options,
    capabilities_from_dependency_rows,
    claim_and_validate_job_inputs,
    inspect_dependencies,
    is_bundled_runtime,
    load_user_settings,
    missing_installable_packages,
    parse_job_request_options,
    persist_job_settings,
    save_user_settings,
    spawn_orphan_cleanup_thread,
)
from report_to_wechat.app.workbench.eta_store import EtaStore, resolve_eta_profile
from report_to_wechat.app.workbench.result_store import (
    HtmlResultSource,
    create_spill_dir,
    enforce_html_memory_budget,
    resolve_html_result_source,
    retry_unlink_paths,
)
from report_to_wechat.app.workbench.runner import JobRunner, RunnerRuntime
from report_to_wechat.app.workbench.state import (
    CLIENT_HEARTBEAT_TIMEOUT_S,
    IDLE_SHUTDOWN_GRACE_S,
    JOB_RETENTION_S,
    InstallState,
    JobItemState,
    JobState,
    WorkbenchConfig,
    write_owner_marker,
)
from report_to_wechat.app.workbench.upload_store import UploadStore
from report_to_wechat.domain.job_policy import (
    PlatformCapabilities,
    UserSettings,
    is_word_source,
)

MAX_INSTALL_LOG_CHARS = 20000


class WorkbenchBusyError(ValueError):
    """Raised when an operation cannot run because another job or install holds the lock."""


@runtime_checkable
class _CleanupWaitHost(Protocol):
    def wait_pending_cleanup(self, timeout_s: float = 15.0) -> None: ...


class Workbench:
    """Application service managing local conversion jobs, uploads, settings, and health."""

    def __init__(
        self,
        engine_root: Path,
        host: PlatformHost,
        *,
        config: WorkbenchConfig | None = None,
    ) -> None:
        self.engine_root = engine_root.resolve()
        self.host = host
        self.config = WorkbenchConfig() if config is None else config
        self.token = secrets.token_hex(24)
        self.lock = threading.RLock()
        self._dep_lock = threading.Lock()
        self.operation_lock = threading.Lock()
        self.jobs: dict[str, JobState] = {}
        self.last_job_id: str | None = None
        self.clients: dict[str, float] = {}
        self.last_activity = time.monotonic()
        self.install = InstallState()
        self.closing = False
        self.window_failure: str | None = None
        self._dependencies_cache: list[dict[str, str | bool]] | None = None
        self._reapers: list[threading.Thread] = []
        self._pending_spill_deletes: list[Path] = []
        self._spill_dir = create_spill_dir(self.config.temp_root, write_owner_marker)
        self.upload_store = UploadStore(
            max_total_bytes=self.config.max_staged_upload_bytes,
            temp_root=self.config.temp_root,
        )
        paths = self.host.app_paths()
        profile = resolve_eta_profile(self.host.platform_kind, self.config.eta_profile)
        self.eta_store = EtaStore(
            paths.eta_file, legacy_eta_file=paths.legacy_eta_file, profile=profile
        )
        self._runner = JobRunner(
            RunnerRuntime(
                engine_root=self.engine_root,
                host=self.host,
                lock=self.lock,
                operation_lock=self.operation_lock,
                upload_store=self.upload_store,
                eta_store=self.eta_store,
                spill_dir=self._spill_dir,
                config=self.config,
                register_reaper=self._start_reaper,
                enforce_memory_budget=self.enforce_html_memory_budget,
            )
        )

    def enforce_html_memory_budget(self) -> int:
        """Spill oldest in-memory HTML payloads outside lock when total exceeds budget."""
        spilled, remaining_orphans = enforce_html_memory_budget(
            self.lock,
            self.jobs,
            last_job_id=self.last_job_id,
            spill_dir=self._spill_dir,
            budget_bytes=self.config.html_memory_budget_bytes,
        )
        if remaining_orphans:
            with self.lock:
                self._pending_spill_deletes.extend(remaining_orphans)
        return spilled

    def is_bundled(self) -> bool:
        """Return True when running from a packaged runtime."""
        if self.config.bundled is not None:
            return self.config.bundled
        return is_bundled_runtime(self.engine_root)

    def is_busy(self) -> bool:
        """Return True while a conversion batch or dependency install holds the lock."""
        return self.operation_lock.locked()

    def load_settings(self) -> UserSettings:
        """Read persisted user preferences from `AppPaths.settings_file`."""
        return load_user_settings(self.host.app_paths().settings_file)

    def save_settings(self, settings: UserSettings) -> None:
        """Atomically persist user preferences to `AppPaths.settings_file`."""
        save_user_settings(self.host.app_paths().settings_file, settings)

    def start_orphan_cleanup_async(self) -> threading.Thread | None:
        """W11: remove orphaned temp dirs and platform Office orphans in a background thread."""
        return spawn_orphan_cleanup_thread(
            self.config.is_process_alive,
            self.config.on_startup_cleanup,
            temp_root=self.config.temp_root,
        )

    def start_dependency_warmup_async(self) -> threading.Thread:
        """Pre-warm dependency inspection cache on a background thread at startup."""
        thread = threading.Thread(
            target=self._run_safe_word_cleanup,
            args=(self.check_dependencies,),
            daemon=True,
        )
        thread.start()
        return thread

    def check_dependencies(self, *, force: bool = False) -> list[dict[str, str | bool]]:
        """W1: inspect environment dependencies with serialized permanent cache until `force=True`."""
        with self._dep_lock:
            with self.lock:
                if not force and self._dependencies_cache is not None:
                    return [dict(row) for row in self._dependencies_cache]
            rows = inspect_dependencies(
                self.engine_root, self.host, bundled=self.is_bundled()
            )
            with self.lock:
                self._dependencies_cache = rows
            return [dict(row) for row in rows]

    def effective_capabilities(self) -> PlatformCapabilities:
        """Derive effective Office availability from cached dependency inspection."""
        rows = self.check_dependencies(force=False)
        return capabilities_from_dependency_rows(
            rows, default_word_installed=lambda: self.host.word_installed
        )

    def invalidate_dependency_cache(self) -> None:
        """Clear cached dependency rows (called after dependency install)."""
        with self.lock:
            self._dependencies_cache = None

    def get_status_payload(self, *, force: bool = False) -> dict[str, object]:
        """Build the frozen `GET /api/status` JSON payload."""
        deps = self.check_dependencies(force=force)
        with self.lock:
            last = self.jobs.get(self.last_job_id) if self.last_job_id else None
            last_obj = (
                {"id": last.job_id, "state": last.state} if last is not None else None
            )
            return {
                "dependencies": deps,
                "busy": self.is_busy(),
                "install": self.install.to_dict(),
                "last_job": last_obj,
                "window_failure": self.window_failure,
            }

    def create_job(
        self,
        request: Mapping[str, object],
        *,
        persist_settings: bool = True,
    ) -> str:
        """Validate request, atomically claim uploads, lock execution, and launch conversion."""
        if self.is_closing():
            raise ValueError("工作台正在关闭。")
        validated, settings, toc = parse_job_request_options(dict(request))
        policy = JobBatchPolicy(
            modes=validated.modes,
            capabilities=self.effective_capabilities(),
            forecast_tables=settings.forecast_tables,
            include_toc=toc,
        )
        items, claimed_ids = claim_and_validate_job_inputs(
            request.get("inputs"),
            policy,
            host=self.host,
            upload_store=self.upload_store,
        )
        if not self.operation_lock.acquire(blocking=False):
            self.upload_store.unclaim_many(claimed_ids)
            raise ValueError("正在转换或安装依赖，请等待完成。")
        if self.is_closing():
            self.operation_lock.release()
            self.upload_store.unclaim_many(claimed_ids)
            raise ValueError("工作台正在关闭。")
        job = JobState(
            job_id=secrets.token_hex(12),
            items=items,
            modes=validated.modes,
            toc=toc,
            forecast_tables=settings.forecast_tables,
            title_type=validated.title_type,
            title_prefix=settings.title_prefix,
            title_options=build_title_options(settings),
            expires_monotonic=time.monotonic() + JOB_RETENTION_S,
        )
        return self._launch_job(
            job, settings, claimed_ids, persist_settings=persist_settings
        )

    def _launch_job(
        self,
        job: JobState,
        settings: UserSettings,
        claimed_ids: list[str],
        *,
        persist_settings: bool = True,
    ) -> str:
        previous = self.last_job_id
        try:
            with self.lock:
                self.jobs[job.job_id] = job
                self.last_job_id = job.job_id
                self.last_activity = time.monotonic()
            threading.Thread(target=self._runner.run, args=(job,), daemon=True).start()
            if persist_settings:
                persist_job_settings(
                    self.host.app_paths().settings_file, job.modes, settings
                )
            return job.job_id
        except Exception:
            with self.lock:
                self.jobs.pop(job.job_id, None)
                if self.last_job_id == job.job_id:
                    self.last_job_id = previous
            self.upload_store.unclaim_many(claimed_ids)
            self.operation_lock.release()
            raise

    def get_job_payload(self, job_id: str) -> dict[str, object] | None:
        """Build `GET /api/jobs/<job_id>` payload with server-clock ETA."""
        store = self.eta_store.load()
        with self.lock:
            job = self.jobs.get(job_id)
            if job is None:
                return None
            return job_reports.build_job_payload(
                job, time.time(), store, profile=self.eta_store.profile
            )

    def has_job(self, job_id: str) -> bool:
        """Return True if `job_id` exists in active memory."""
        with self.lock:
            return job_id in self.jobs

    def get_result_html_source(
        self, job_id: str, index: int
    ) -> tuple[str, HtmlResultSource | None]:
        """Return lock-free handle for `GET /result/<job>/<idx>` without disk I/O in lock."""
        with self.lock:
            return resolve_html_result_source(self.jobs, job_id, index)

    def build_item_error_report(self, job_id: str, index: int) -> tuple[str, str]:
        """Build redacted plain-text error report outside lock for a failed item."""
        with self.lock:
            job = self.jobs.get(job_id)
            if job is None or not 0 <= index < len(job.items):
                return "missing", ""
            item = job.items[index]
            if item.state != "error":
                return "not_error", ""
            report_job, report_item = job_reports.snapshot_item_error_report(job, item)
        return "ok", job_reports.format_item_error_report(
            report_job,
            report_item,
            packaged=self.is_bundled(),
            host=self.host,
        )

    def cancel_job(self, job_id: str | None) -> None:
        """Mark a specific active job (or all active jobs when `job_id` is None) for cancellation."""
        with self.lock:
            if not job_id:
                for active_job in self.jobs.values():
                    if active_job.state != "done":
                        active_job.cancel = True
                return
            job = self.jobs.get(job_id)
            if job is not None and job.state != "done":
                job.cancel = True

    def discard_uploads(self, upload_ids: object) -> None:
        """Release staged upload IDs when a browser batch submission aborts."""
        if isinstance(upload_ids, list):
            clean = [uid for uid in upload_ids[:60] if isinstance(uid, str)]
            self.upload_store.release_many(clean)

    def start_install(self) -> None:
        """Start background pip installation for missing source-mode packages."""
        if self.is_closing():
            raise ValueError("工作台正在关闭。")
        if not self.operation_lock.acquire(blocking=False):
            raise ValueError("当前正在转换或安装，请稍后重试。")
        if self.is_closing():
            self.operation_lock.release()
            raise ValueError("工作台正在关闭。")
        with self.lock:
            self.install = InstallState(state="running", phase="preparing")
        try:
            threading.Thread(target=self._run_install_worker, daemon=True).start()
        except Exception:
            with self.lock:
                self.install.state = "error"
                self.install.phase = "error"
            self.operation_lock.release()
            raise

    def _run_install_worker(self) -> None:
        try:
            missing = missing_installable_packages(self.check_dependencies(force=True))
            callbacks = InstallCallbacks(
                on_phase=self._set_install_phase, on_log=self._append_install_log
            )
            install_packages(missing, callbacks)
            self.invalidate_dependency_cache()
            still_missing = missing_installable_packages(
                self.check_dependencies(force=True)
            )
            if still_missing:
                raise RuntimeError(
                    f"安装后仍无法导入：{'、'.join(still_missing)}。请退出后重新启动工作台。"
                )
            with self.lock:
                self.install.state = "done"
                self.install.phase = "done"
        except (OSError, RuntimeError, subprocess.SubprocessError) as exc:
            self._append_install_log(str(exc))
            with self.lock:
                self.install.state = "error"
                self.install.phase = "error"
        finally:
            self.operation_lock.release()

    def _set_install_phase(self, phase: str, source: str) -> None:
        with self.lock:
            self.install.phase = phase
            self.install.source = source

    def _append_install_log(self, line: str) -> None:
        with self.lock:
            self.install.log = (self.install.log + line + "\n")[-MAX_INSTALL_LOG_CHARS:]

    def record_heartbeat(self, client_id: str) -> None:
        """Record a home-page client heartbeat; rejects once shutdown starts."""
        with self.lock:
            if self.closing:
                raise ValueError("工作台正在关闭。")
            self.clients[client_id[:100]] = time.monotonic()
            self.last_activity = time.monotonic()

    def release_client(self, client_id: str) -> None:
        """Remove a closing home-page client immediately."""
        with self.lock:
            self.clients.pop(client_id[:100], None)

    def record_result_heartbeat(self, job_id: str | None, viewer_id: str) -> bool:
        """Extend viewer liveness and retention window; return False if job expired."""
        with self.lock:
            if self.closing:
                raise ValueError("工作台正在关闭。")
            job = self.jobs.get(job_id) if job_id else None
            if job is None:
                return False
            now = time.monotonic()
            job.viewers[viewer_id[:100]] = now
            job.last_viewer_monotonic = now
            job.expires_monotonic = now + JOB_RETENTION_S
            self.last_activity = now
            return True

    def release_result_viewer(self, job_id: str | None, viewer_id: str) -> None:
        """Unregister a closing result-page viewer."""
        with self.lock:
            job = self.jobs.get(job_id) if job_id else None
            if job is not None and job.viewers.pop(viewer_id[:100], None) is not None:
                job.last_viewer_monotonic = time.monotonic()

    def begin_shutdown(self) -> None:
        """Atomically acquire operation lock and mark closing; raises WorkbenchBusyError if busy."""
        if not self.operation_lock.acquire(blocking=False):
            raise WorkbenchBusyError("转换或安装尚未结束，请等待完成后退出。")
        with self.lock:
            self.closing = True

    def cancel_all_for_shutdown(self) -> None:
        """Stop new admissions and cancel all active jobs on shell EOF or forced teardown."""
        with self.lock:
            self.closing = True
            for active_job in self.jobs.values():
                if active_job.state != "done":
                    active_job.cancel = True

    def rollback_shutdown(self) -> None:
        """Undo `begin_shutdown` if scheduling server shutdown fails."""
        with self.lock:
            self.closing = False
        if self.operation_lock.locked():
            self.operation_lock.release()

    def wait_office_cleanup(self, timeout_s: float = 15.0) -> None:
        """Wait for active Word reapers and macOS delayed Office cleanup threads."""
        deadline = time.monotonic() + max(0.0, timeout_s)
        with self.lock:
            reapers = list(self._reapers)
        for thread in reapers:
            thread.join(timeout=max(0.0, deadline - time.monotonic()))
        with self.lock:
            self._reapers = [t for t in self._reapers if t.is_alive()]
        if isinstance(self.host, _CleanupWaitHost):
            self.host.wait_pending_cleanup(max(0.0, deadline - time.monotonic()))

    def _run_safe_word_cleanup(self, callback: Callable[[], None]) -> None:
        try:
            callback()
        except (OSError, RuntimeError, subprocess.SubprocessError):
            return

    def _start_reaper(
        self, marker: str, item: JobItemState, *, from_kill: bool = False
    ) -> None:
        if not is_word_source(item.name):
            return
        with self.lock:
            detected = tuple(item.detected_modes)
        if detected == ("summary_xml",):
            return
        if self.host.platform_kind is PlatformKind.WINDOWS:
            thread = threading.Thread(
                target=self.host.reap_word_instance, args=(marker,), daemon=True
            )
        elif not from_kill and self.config.on_word_worker_failed is not None:
            thread = threading.Thread(
                target=self._run_safe_word_cleanup,
                args=(self.config.on_word_worker_failed,),
                daemon=True,
            )
        else:
            return
        with self.lock:
            self._reapers = [t for t in self._reapers if t.is_alive()] + [thread]
        thread.start()

    def _prune_expired_locked(self, now: float) -> None:
        self._pending_spill_deletes = retry_unlink_paths(self._pending_spill_deletes)
        self.clients = {
            k: ts
            for k, ts in self.clients.items()
            if now - ts < CLIENT_HEARTBEAT_TIMEOUT_S
        }
        grace = self.config.superseded_job_retention_s
        expired_jobs: list[str] = []
        for jid, job in self.jobs.items():
            job.prune_stale_viewers(now, CLIENT_HEARTBEAT_TIMEOUT_S)
            if job.state == "done" and job.is_expired(
                now, is_last_job=(jid == self.last_job_id), superseded_grace_s=grace
            ):
                expired_jobs.append(jid)
        for jid in expired_jobs:
            self._pending_spill_deletes.extend(self.jobs.pop(jid).cleanup_spills())

    def _is_idle_locked(self, now: float) -> bool:
        if self.config.shell_mode or self.clients:
            return False
        if (now - self.last_activity) <= IDLE_SHUTDOWN_GRACE_S:
            return False
        return not any(
            job.viewers and now < job.expires_monotonic for job in self.jobs.values()
        )

    def maintain_once(self) -> bool:
        """Prune expired jobs/uploads/clients; return True when idle auto-exit should fire."""
        now = time.monotonic()
        with self.lock:
            self._prune_expired_locked(now)
            if not self.operation_lock.locked():
                self.upload_store.prune_expired(now)
            should_stop = not self.operation_lock.locked() and self._is_idle_locked(now)
        if not should_stop or not self.operation_lock.acquire(blocking=False):
            return False
        with self.lock:
            if self._is_idle_locked(time.monotonic()):
                self.closing = True
                return True
        self.operation_lock.release()
        return False

    def is_closing(self) -> bool:
        """Return True once workbench shutdown has started."""
        with self.lock:
            return self.closing

    def start_maintenance_loop(
        self, on_idle_shutdown: Callable[[], None], *, poll_interval_s: float = 2.0
    ) -> threading.Thread:
        """Spawn the background maintenance thread."""

        def loop() -> None:
            while not self.is_closing():
                time.sleep(poll_interval_s)
                if self.is_closing():
                    return
                if self.maintain_once():
                    on_idle_shutdown()
                    return

        thread = threading.Thread(target=loop, daemon=True)
        thread.start()
        return thread

    def _wait_active_jobs(self, timeout_s: float) -> None:
        deadline = time.monotonic() + timeout_s
        while time.monotonic() < deadline:
            with self.lock:
                active = any(j.state != "done" for j in self.jobs.values())
            if not active:
                return
            time.sleep(0.1)

    def shutdown(self) -> None:
        """Cancel active jobs, wait for workers and Office cleanup, then clean up temp files."""
        self.cancel_all_for_shutdown()
        self._wait_active_jobs(17.0)
        self.wait_office_cleanup(15.0)
        with self.lock:
            for job in self.jobs.values():
                self._pending_spill_deletes.extend(job.cleanup_spills())
            self.jobs.clear()
            self._pending_spill_deletes = retry_unlink_paths(
                self._pending_spill_deletes
            )
        self.upload_store.close()
        shutil.rmtree(self._spill_dir, ignore_errors=True)
