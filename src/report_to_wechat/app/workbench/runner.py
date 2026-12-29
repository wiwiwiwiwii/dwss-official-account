"""Conversion batch job runner executing isolated worker subprocesses.

Implements:
- W2: stores finished WeChat HTML as UTF-8 bytes (or disk spill) without decoding to `str`.
- W3: releases each staged upload disk file immediately once the item begins running.
- W11: only attaches Word reaper threads when Word was actually started or killed mid-run.
"""

from __future__ import annotations

import importlib
import logging
import os
import secrets
import shutil
import subprocess
import tempfile
import threading
import time
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol, runtime_checkable

from report_to_wechat.app.dependency_installer import resolve_python_executable
from report_to_wechat.app.ports import PlatformHost
from report_to_wechat.app.workbench.eta_store import EtaStore
from report_to_wechat.app.workbench import result_store
from report_to_wechat.app.workbench.state import (
    INTERNAL_PREFIXES,
    JOB_RETENTION_S,
    ItemProgress,
    JobItemState,
    JobState,
    WorkbenchConfig,
    WorkerLaunchSpec,
    apply_worker_log_line,
    build_worker_arguments,
    read_metadata_file,
    write_owner_marker,
)
from report_to_wechat.app.workbench.upload_store import UploadStore
from report_to_wechat.domain.diagnostics import (
    collect_raw_warnings,
    match_failure_hint,
)
from report_to_wechat.domain.eta import parse_sub_line
from report_to_wechat.domain.job_policy import AUTO_TYPE, is_ppt_source
from report_to_wechat.domain.titles import build_title

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
COPY_CHUNK_BYTES = 4 * 1024 * 1024
KILL_GRACE_S = 15.0
LOG_POLL_INTERVAL_S = 0.2
MAX_LOG_LINES = 200


@runtime_checkable
class _DocxStatsCallable(Protocol):
    def __call__(self, path: Path) -> Mapping[str, object] | None: ...


class _PollableProcess(Protocol):
    def poll(self) -> int | None: ...


def _default_docx_stats(path: Path) -> Mapping[str, object] | None:
    try:
        module = importlib.import_module("report_to_wechat.adapters.ooxml")
    except ImportError:
        return None
    fn: object = module.__dict__.get("docx_stats")
    if not isinstance(fn, _DocxStatsCallable):
        return None
    try:
        return fn(path)
    except (OSError, ValueError):
        return None


def _package_parent_dir() -> Path:
    return Path(__file__).resolve().parents[3]


def _default_worker_command(spec: WorkerLaunchSpec) -> list[str]:
    worker_args = build_worker_arguments(
        spec.engine_root, spec.source, spec.output, spec.metadata, spec.job
    )
    worker_script = _package_parent_dir() / "convert_worker.py"
    if worker_script.is_file():
        return [resolve_python_executable(), "-B", str(worker_script), *worker_args]
    return [
        resolve_python_executable(),
        "-B",
        "-m",
        "report_to_wechat.app.worker_cli",
        *worker_args,
    ]


def _worker_pythonpath(existing: str | None) -> str:
    parent = str(_package_parent_dir())
    if not existing:
        return parent
    parts = [part for part in existing.split(os.pathsep) if part]
    if parent in parts:
        return existing
    return os.pathsep.join([parent, *parts])


class _ReaperRegistrar(Protocol):
    def __call__(
        self, marker: str, item: JobItemState, *, from_kill: bool = False
    ) -> None: ...


@dataclass(slots=True)
class RunnerRuntime:
    """Shared collaborators passed from `Workbench` into `JobRunner`."""

    engine_root: Path
    host: PlatformHost
    lock: threading.RLock
    operation_lock: threading.Lock
    upload_store: UploadStore
    eta_store: EtaStore
    spill_dir: Path
    config: WorkbenchConfig
    register_reaper: _ReaperRegistrar
    enforce_memory_budget: Callable[[], int] | None = None


@dataclass(frozen=True, slots=True)
class _ItemPaths:
    source: Path
    output: Path
    metadata: Path
    log: Path


@dataclass(frozen=True, slots=True)
class _CompletionData:
    index: int
    paths: _ItemPaths
    log_text: str
    finished_at: float


class JobRunner:
    """Executes conversion batches sequentially while streaming worker progress."""

    def __init__(self, runtime: RunnerRuntime) -> None:
        self._rt = runtime
        self._exiting_ppt_pid: int | None = None

    def run(self, job: JobState) -> None:
        """Execute all items in `job`, releasing staged uploads and operation lock on exit."""
        try:
            with self._rt.lock:
                job.state = "running"
            for index, item in enumerate(job.items):
                self._run_item(job, item, index)
        finally:
            self._finish_batch(job)

    def _finish_batch(self, job: JobState) -> None:
        for item in job.items:
            if item.upload_id is not None:
                self._rt.upload_store.release_claimed(item.upload_id)
        with self._rt.lock:
            unkillable = job.unkillable
        if not unkillable and self._rt.operation_lock.locked():
            self._rt.operation_lock.release()
        now = time.monotonic()
        with self._rt.lock:
            job.state = "done"
            job.completed_monotonic = now
            job.expires_monotonic = now + JOB_RETENTION_S

    def _run_item(self, job: JobState, item: JobItemState, index: int) -> None:
        with self._rt.lock:
            if job.cancel or job.unkillable:
                item.state = "cancelled"
                if item.upload_id is not None:
                    self._rt.upload_store.release_claimed(item.upload_id)
                return
            item.state = "running"
            item.started_at_s = time.time()
            item.log = []
            item.exit_code = None
            item.step_times = []
            item.progress = ItemProgress(0, 0, "准备文件")
            item.toc = job.toc
        try:
            self._execute_in_tempdir(job, item, index)
        except (OSError, RuntimeError, ValueError, subprocess.SubprocessError) as exc:
            with self._rt.lock:
                item.state = "error"
                item.error = str(exc)
                item.hint = match_failure_hint(str(exc), "\n".join(item.log))

    def _execute_in_tempdir(
        self, job: JobState, item: JobItemState, index: int
    ) -> None:
        temp_dir_arg = (
            str(self._rt.config.temp_root)
            if self._rt.config.temp_root is not None
            else None
        )
        with tempfile.TemporaryDirectory(
            prefix="wechat-workbench-",
            dir=temp_dir_arg,
            ignore_cleanup_errors=True,
        ) as directory:
            temp = Path(directory)
            write_owner_marker(temp)
            source = self._stage_item_source(job, item, temp)
            if source is None or not self._wait_previous_powerpoint(job, item, source):
                with self._rt.lock:
                    item.state = "cancelled"
                return
            paths = _ItemPaths(
                source=source,
                output=temp / "result.html",
                metadata=temp / "metadata.json",
                log=temp / "worker.log",
            )
            self._launch_and_collect(job, item, index, paths)

    def _stage_item_source(
        self, job: JobState, item: JobItemState, temp_dir: Path
    ) -> Path | None:
        target = temp_dir / ("input" + Path(item.name).suffix.lower())
        if item.upload_id is not None and item.staged_upload_path is not None:
            try:
                try:
                    os.replace(item.staged_upload_path, target)
                except OSError:
                    shutil.copyfile(item.staged_upload_path, target)
            finally:
                # W3: free staged disk upload immediately once item staging completes.
                self._rt.upload_store.release_claimed(item.upload_id)
                item.staged_upload_path = None
            return target
        if item.source_path is None:
            raise RuntimeError("缺少待转换文件路径。")
        with item.source_path.open("rb") as reader, target.open("wb") as writer:
            while True:
                chunk = reader.read(COPY_CHUNK_BYTES)
                if not chunk:
                    break
                writer.write(chunk)
                with self._rt.lock:
                    if job.cancel:
                        return None
        return target

    def _wait_previous_powerpoint(
        self, job: JobState, item: JobItemState, source: Path
    ) -> bool:
        if self._exiting_ppt_pid is None or not is_ppt_source(source.name):
            return True
        self._record_lines(item, ["等待上一份的 PowerPoint 退出…"])
        done = self._rt.host.wait_powerpoint_exit(
            self._exiting_ppt_pid, lambda: job.cancel
        )
        if done:
            self._exiting_ppt_pid = None
            return True
        with self._rt.lock:
            if job.cancel:
                return False
        raise RuntimeError(
            "上一份转换启动的 PowerPoint 仍未退出，为避免冲突已停止本次转换。"
        )

    def _launch_and_collect(
        self, job: JobState, item: JobItemState, index: int, paths: _ItemPaths
    ) -> None:
        marker = secrets.token_hex(8)
        cmd_builder = self._rt.config.worker_command_builder or _default_worker_command
        launch_spec = WorkerLaunchSpec(
            engine_root=self._rt.engine_root,
            source=paths.source,
            output=paths.output,
            metadata=paths.metadata,
            log=paths.log,
            job=job,
        )
        args = cmd_builder(launch_spec)
        env = dict(
            os.environ,
            PYTHONIOENCODING="utf-8",
            PYTHONUNBUFFERED="1",
            PYTHONPATH=_worker_pythonpath(os.environ.get("PYTHONPATH")),
            WECHAT_WORKBENCH_MARKER=marker,
        )
        with paths.log.open("w", encoding="utf-8") as log_handle:
            process = subprocess.Popen(
                args,
                stdout=log_handle,
                stderr=subprocess.STDOUT,
                env=env,
                cwd=str(self._rt.engine_root),
                creationflags=NO_WINDOW,
            )
            self._populate_docx_stats(item, paths.source)
            stop_reason = self._follow_log(job, item, paths.log, process, marker)
        finished_at = time.time()
        self._settle_powerpoint(
            item, clean_exit=(stop_reason is None and process.returncode == 0)
        )
        log_text = self._read_worker_log_text(item, paths.log)
        with self._rt.lock:
            item.exit_code = process.returncode
        if self._handle_abnormal_stop(job, item, stop_reason, process):
            return
        if process.returncode != 0 or not paths.output.is_file():
            self._handle_worker_failure(item, process.returncode, marker, log_text)
        completion = _CompletionData(index, paths, log_text, finished_at)
        self._finalize_done_item(job, item, completion)

    def _populate_docx_stats(self, item: JobItemState, source: Path) -> None:
        if source.suffix.lower() != ".docx":
            return
        reader = self._rt.config.stats_reader or _default_docx_stats
        stats = reader(source)
        with self._rt.lock:
            item.stats = stats

    def _watch_unkillable_process(
        self, process: _PollableProcess, job: JobState, item: JobItemState
    ) -> None:
        while process.poll() is None:
            time.sleep(1.0)
        if item.ppt_pid is not None:
            self._rt.host.kill_powerpoint_process(item.ppt_pid)
        with self._rt.lock:
            job.unkillable = False
        if self._rt.operation_lock.locked():
            self._rt.operation_lock.release()

    def _handle_abnormal_stop(
        self,
        job: JobState,
        item: JobItemState,
        stop_reason: str | None,
        process: subprocess.Popen[bytes],
    ) -> bool:
        if stop_reason == "cancel":
            with self._rt.lock:
                item.state = "cancelled"
            return True
        if stop_reason == "unkillable":
            with self._rt.lock:
                job.unkillable = True
                item.state = "error"
                item.error = (
                    "转换进程无法终止，为避免与残留进程冲突，工作台已暂停接受新任务。"
                    "待进程退出后将自动恢复，也可关闭工作台重新启动。"
                )
            threading.Thread(
                target=self._watch_unkillable_process,
                args=(process, job, item),
                daemon=True,
            ).start()
            return True
        if stop_reason == "timeout":
            minutes = int(self._rt.config.item_timeout_s // 60)
            raise RuntimeError(
                f"转换超过 {minutes} 分钟仍未完成，已自动停止。请检查报告内容后重试。"
            )
        return False

    def _handle_worker_failure(
        self,
        item: JobItemState,
        returncode: int | None,
        marker: str,
        log_text: str,
    ) -> None:
        if returncode == 0 and item.ppt_pid is not None:
            self._rt.host.kill_powerpoint_process(item.ppt_pid)
        # W11: only mount Word reaper when Word step actually started.
        if item.progress.step >= 1:
            self._rt.register_reaper(marker, item, from_kill=False)
        last = next(
            (line.strip() for line in reversed(log_text.splitlines()) if line.strip()),
            "",
        )
        suffix = f"\n{last}" if last else "转换没有生成结果。"
        raise RuntimeError(f"转换进程退出码 {returncode}。{suffix}")

    def _finalize_done_item(
        self,
        job: JobState,
        item: JobItemState,
        completion: _CompletionData,
    ) -> None:
        # Prepare or zero-copy spill large outputs outside Workbench.lock.
        prepared = result_store.prepare_html_payload_from_file(
            completion.paths.output,
            spill_dir=self._rt.spill_dir,
            threshold_bytes=self._rt.config.html_memory_threshold_bytes,
        )
        warnings = collect_raw_warnings(completion.log_text)
        metadata, meta_warning = read_metadata_file(completion.paths.metadata, warnings)
        if meta_warning is not None:
            warnings.append(meta_warning)
        main_title = _meta_str(metadata, "main_title")
        subtitle = _meta_str(metadata, "subtitle") or _meta_str(metadata, "title")
        title_type = job.title_type
        if title_type == AUTO_TYPE:
            title_type = _meta_str(metadata, "report_kind") or "深度"
        title = build_title(main_title, subtitle, title_type, options=job.title_options)
        with self._rt.lock:
            item.html_bytes = _meta_int(metadata, "html_bytes")
            old_spill = item.attach_prepared_html(prepared)
            item.state = "done"
            item.title = title
            item.main_title = main_title
            item.subtitle = subtitle
            item.title_type = title_type
            item.self_check = _meta_str(metadata, "self_check")
            item.self_check_hint = _meta_str(metadata, "self_check_hint")
            item.forecast_stripped = bool(metadata.get("forecast_stripped"))
            item.forecast_appended = bool(metadata.get("forecast_appended"))
            item.url = f"result/{job.job_id}/{completion.index}"
            item.warnings = warnings
            snapshot = item.to_eta_snapshot()
        if old_spill is not None:
            result_store.retry_unlink_paths([old_spill])
        if self._rt.enforce_memory_budget is not None:
            try:
                self._rt.enforce_memory_budget()
            except OSError as exc:
                logging.getLogger(__name__).warning("旧结果溢写磁盘失败：%s", exc)
        self._rt.eta_store.learn_and_save(
            snapshot, completion.finished_at, job_modes=job.modes
        )

    def _settle_powerpoint(self, item: JobItemState, *, clean_exit: bool) -> None:
        if item.ppt_pid is None:
            return
        if item.ppt_quit:
            self._exiting_ppt_pid = item.ppt_pid
        elif clean_exit:
            self._rt.host.kill_powerpoint_process(item.ppt_pid)

    def _read_worker_log_text(self, item: JobItemState, log_path: Path) -> str:
        try:
            raw = log_path.read_text(encoding="utf-8", errors="replace")
            return "".join(
                line
                for line in raw.splitlines(True)
                if not line.startswith(INTERNAL_PREFIXES)
                and parse_sub_line(line) is None
            )
        except OSError:
            with self._rt.lock:
                return "\n".join(item.log)

    def _follow_log(
        self,
        job: JobState,
        item: JobItemState,
        log_path: Path,
        process: subprocess.Popen[bytes],
        marker: str,
    ) -> str | None:
        pending, stop_reason = "", None
        deadline = time.monotonic() + self._rt.config.item_timeout_s
        kill_deadline: float | None = None
        with log_path.open("r", encoding="utf-8", errors="replace") as reader:
            while True:
                finished = process.poll() is not None
                if not finished and stop_reason is None:
                    stop_reason, kill_deadline = self._check_cancel_or_timeout(
                        job, item, process, marker, deadline
                    )
                pending, had_chunk = self._drain_log_chunk(item, reader.read(), pending)
                if had_chunk:
                    continue
                done, stop_reason = self._poll_wait_step(
                    process,
                    finished=finished,
                    stop_reason=stop_reason,
                    kill_deadline=kill_deadline,
                )
                if done:
                    break
        if pending.strip():
            self._record_lines(item, [pending])
        self._cleanup_ppt_after_stop(item, stop_reason, process.returncode)
        return stop_reason

    def _poll_wait_step(
        self,
        process: subprocess.Popen[bytes],
        *,
        finished: bool,
        stop_reason: str | None,
        kill_deadline: float | None,
    ) -> tuple[bool, str | None]:
        if finished:
            return True, stop_reason
        if kill_deadline is not None and time.monotonic() > kill_deadline:
            reason = "unkillable" if process.poll() is None else stop_reason
            return True, reason
        time.sleep(LOG_POLL_INTERVAL_S)
        return False, stop_reason

    def _cleanup_ppt_after_stop(
        self, item: JobItemState, stop_reason: str | None, returncode: int | None
    ) -> None:
        if (stop_reason or returncode) and item.ppt_pid is not None:
            self._rt.host.kill_powerpoint_process(item.ppt_pid)

    def _drain_log_chunk(
        self, item: JobItemState, chunk: str, pending: str
    ) -> tuple[str, bool]:
        if not chunk:
            return pending, False
        lines = (pending + chunk).split("\n")
        remainder = lines.pop()
        self._record_lines(item, lines)
        return remainder, True

    def _check_cancel_or_timeout(
        self,
        job: JobState,
        item: JobItemState,
        process: subprocess.Popen[bytes],
        marker: str,
        deadline: float,
    ) -> tuple[str | None, float | None]:
        with self._rt.lock:
            cancelled = job.cancel
        if not cancelled and time.monotonic() <= deadline:
            return None, None
        reason = "cancel" if cancelled else "timeout"
        self._rt.host.kill_process_tree(process.pid)
        self._rt.register_reaper(marker, item, from_kill=True)
        return reason, time.monotonic() + KILL_GRACE_S

    def _record_lines(self, item: JobItemState, lines: Sequence[str]) -> None:
        with self._rt.lock:
            now = time.time()
            for raw in lines:
                line = raw.rstrip()
                if line:
                    apply_worker_log_line(item, line, now)
            del item.log[:-MAX_LOG_LINES]


def _meta_str(metadata: Mapping[str, object], key: str) -> str:
    val = metadata.get(key)
    return val if isinstance(val, str) else ""


def _meta_int(metadata: Mapping[str, object], key: str) -> int | None:
    val = metadata.get(key)
    return val if isinstance(val, int) and not isinstance(val, bool) else None
