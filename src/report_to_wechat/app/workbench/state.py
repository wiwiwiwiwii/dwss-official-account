"""Typed state dataclasses for workbench jobs, items, installation, and configuration.

Implements W2 (store finished HTML as raw UTF-8 `bytes` or spill to temp disk
file when above threshold, eliminating PEP 393 2x-4x memory inflation and
per-request `.encode('utf-8')` copies).
"""

from __future__ import annotations

import json
import os
import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path

from report_to_wechat.app.ports import PlatformKind
from report_to_wechat.app.workbench.result_store import (
    HTML_MEMORY_THRESHOLD_BYTES,
    HTML_TOTAL_MEMORY_BUDGET_BYTES,
    PreparedHtmlPayload,
)
from report_to_wechat.domain.eta import (
    BudgetStep,
    EtaItemSnapshot,
    EtaProfile,
    ItemEtaDisplay,
    StepArrival,
    SubProgressState,
    extract_features_from_mapping,
    parse_budget_line,
    parse_sub_line,
    record_sub_progress,
)
from report_to_wechat.domain.job_policy import is_ppt_source, is_slide_source
from report_to_wechat.domain.titles import TitleFormatOptions

STEP_LINE_RE = re.compile(r"^\[STEP (\d+)/(\d+)\]\s*(.*)$")
PID_RE = re.compile(r"^[0-9]{1,10}$")
INTERNAL_PREFIXES: tuple[str, ...] = (
    "[stats] ",
    "[budget] ",
    "[BUDGET] ",
    "[pptpid] ",
    "[pptquit]",
)
MAX_STEP_MARKS = 32

ITEM_TIMEOUT_S = 30 * 60.0
JOB_RETENTION_S = 7200.0
SUPERSEDED_JOB_RETENTION_S = 120.0
CLIENT_HEARTBEAT_TIMEOUT_S = 600.0
IDLE_SHUTDOWN_GRACE_S = 90.0


@dataclass(frozen=True, slots=True)
class WorkerLaunchSpec:
    """Resolved paths and job descriptor handed to a worker command builder."""

    engine_root: Path
    source: Path
    output: Path
    metadata: Path
    log: Path
    job: JobState


StatsReader = Callable[[Path], Mapping[str, object] | None]
WorkerCommandBuilder = Callable[[WorkerLaunchSpec], list[str]]
LivenessCheck = Callable[[int], bool]


@dataclass(slots=True)
class InstallState:
    """Mutable state of background Python dependency installation."""

    state: str = "idle"
    phase: str = "idle"
    source: str = ""
    log: str = ""

    def to_dict(self) -> dict[str, str]:
        """Serialize for `GET /api/status`."""
        return {
            "state": self.state,
            "phase": self.phase,
            "source": self.source,
            "log": self.log,
        }


@dataclass(slots=True)
class ItemProgress:
    """Current conversion step indicator displayed on the result page."""

    step: int = 0
    total: int = 0
    text: str = ""

    def to_dict(self) -> dict[str, int | str]:
        """Serialize for `GET /api/jobs/<id>`."""
        return {"step": self.step, "total": self.total, "text": self.text}


@dataclass(slots=True)
class JobItemState:
    """Typed per-report runtime state inside a conversion batch."""

    name: str
    state: str = "queued"
    source_path: Path | None = None
    upload_id: str | None = None
    staged_upload_path: Path | None = None
    started_at_s: float | None = None
    log: list[str] = field(default_factory=list)
    exit_code: int | None = None
    step_times: list[StepArrival] = field(default_factory=list)
    budget_steps: dict[int, BudgetStep] = field(default_factory=dict)
    sub_progress: SubProgressState | None = None
    progress: ItemProgress = field(default_factory=ItemProgress)
    toc: bool = True
    stats: Mapping[str, object] | None = None
    detected_modes: list[str] = field(default_factory=list)
    ppt_pid: int | None = None
    ppt_quit: bool = False
    html_data: bytes | None = None
    html_spill_path: Path | None = None
    html_bytes: int | None = None
    title: str = ""
    main_title: str = ""
    subtitle: str = ""
    title_type: str = ""
    self_check: str = ""
    self_check_hint: str = ""
    forecast_stripped: bool = False
    forecast_appended: bool = False
    warnings: list[str] = field(default_factory=list)
    url: str = ""
    error: str = ""
    hint: str = ""

    def attach_prepared_html(self, prepared: PreparedHtmlPayload) -> Path | None:
        """Attach HTML payload prepared outside lock; return any prior spill to unlink."""
        old_spill = self.html_spill_path
        self.html_data = prepared.data
        self.html_spill_path = prepared.spill_path
        if self.html_bytes is None:
            self.html_bytes = prepared.size_bytes
        return old_spill

    def cleanup_html_spill(self) -> bool:
        """Delete any spilled temporary HTML file; return False if a lock prevented removal."""
        if self.html_spill_path is None:
            return True
        try:
            self.html_spill_path.unlink(missing_ok=True)
        except OSError:
            return False
        self.html_spill_path = None
        return True

    def to_eta_snapshot(self) -> EtaItemSnapshot:
        """Build an immutable `EtaItemSnapshot` for pure `domain.eta` estimation."""
        return EtaItemSnapshot(
            name=self.name,
            started_at_s=self.started_at_s,
            stats=self.stats,
            detected_modes=tuple(self.detected_modes),
            toc=self.toc,
            step_times=tuple(self.step_times),
            budget_steps=tuple(self.budget_steps.values()),
            sub_progress=self.sub_progress,
        )

    def to_api_dict(self, eta: ItemEtaDisplay | None = None) -> dict[str, object]:
        """Serialize item state for `GET /api/jobs/<id>` without heavy HTML/path fields."""
        payload: dict[str, object] = {
            "name": self.name,
            "state": self.state,
            "started": self.started_at_s,
            "log": [] if self.state == "done" else list(self.log),
            "progress": self.progress.to_dict(),
            "title": self.title,
            "main_title": self.main_title,
            "subtitle": self.subtitle,
            "title_type": self.title_type,
            "self_check": self.self_check,
            "self_check_hint": self.self_check_hint,
            "html_bytes": self.html_bytes,
            "forecast_stripped": self.forecast_stripped,
            "forecast_appended": self.forecast_appended,
            "url": self.url,
            "error": self.error,
            "hint": self.hint,
        }
        if self.warnings:
            payload["warnings"] = list(self.warnings)
        if eta is not None:
            payload["eta"] = eta.eta_s
            payload["eta_progress"] = eta.progress
            payload["eta_high"] = eta.high_s
        return payload


@dataclass(slots=True)
class JobState:
    """Mutable state of a single conversion batch."""

    job_id: str
    items: list[JobItemState]
    modes: tuple[str, ...]
    toc: bool
    forecast_tables: bool
    title_type: str
    title_prefix: str
    title_options: TitleFormatOptions
    expires_monotonic: float
    completed_monotonic: float | None = None
    last_viewer_monotonic: float | None = None
    state: str = "queued"
    viewers: dict[str, float] = field(default_factory=dict)
    cancel: bool = False
    unkillable: bool = False

    def prune_stale_viewers(self, now: float, timeout_s: float) -> None:
        """Drop result viewers whose last heartbeat is older than `timeout_s`."""
        self.viewers = {k: ts for k, ts in self.viewers.items() if now - ts < timeout_s}

    def is_expired(
        self, now: float, *, is_last_job: bool, superseded_grace_s: float
    ) -> bool:
        """Return True when this completed job exceeded full or superseded retention."""
        if now > self.expires_monotonic:
            return True
        if is_last_job or self.viewers:
            return False
        anchors = [
            ts
            for ts in (self.completed_monotonic, self.last_viewer_monotonic)
            if ts is not None
        ]
        return bool(anchors) and (now - max(anchors)) > superseded_grace_s

    def cleanup_spills(self) -> list[Path]:
        """Delete disk-spilled result HTML files; return any locked paths for later retry."""
        remaining: list[Path] = []
        for item in self.items:
            if not item.cleanup_html_spill() and item.html_spill_path is not None:
                remaining.append(item.html_spill_path)
        return remaining


@dataclass(frozen=True, slots=True)
class WorkbenchConfig:
    """Optional overrides and injected hooks for `Workbench` construction."""

    shell_mode: bool = False
    bundled: bool | None = None
    eta_profile: EtaProfile | None = None
    item_timeout_s: float = ITEM_TIMEOUT_S
    html_memory_threshold_bytes: int = HTML_MEMORY_THRESHOLD_BYTES
    html_memory_budget_bytes: int = HTML_TOTAL_MEMORY_BUDGET_BYTES
    superseded_job_retention_s: float = SUPERSEDED_JOB_RETENTION_S
    max_staged_upload_bytes: int = 500 * 1024 * 1024
    stats_reader: StatsReader | None = None
    worker_command_builder: WorkerCommandBuilder | None = None
    is_process_alive: LivenessCheck | None = None
    on_startup_cleanup: Callable[[], None] | None = None
    on_word_worker_failed: Callable[[], None] | None = None
    temp_root: Path | None = None


def build_worker_arguments(
    engine_root: Path,
    source: Path,
    output: Path,
    metadata_path: Path,
    job: JobState,
) -> list[str]:
    """Assemble worker CLI arguments matching `worker_cli.py` contract."""
    slides = is_slide_source(source.name)
    args = [
        "--root",
        str(engine_root),
        "--source",
        str(source),
        "--output",
        str(output),
        "--metadata",
        str(metadata_path),
        "--modes",
        "slides" if slides else ",".join(job.modes),
    ]
    if not slides:
        if job.toc:
            args.append("--toc")
        if job.forecast_tables:
            args.append("--forecast-tables")
    return args


def extract_required_packages(*, platform_kind: PlatformKind) -> dict[str, str]:
    """Return mapping of pip package name -> importable module name for source mode."""
    packages = {
        "beautifulsoup4": "bs4",
        "python-docx": "docx",
        "Pillow": "PIL.Image",
        "pypdfium2": "pypdfium2",
    }
    if platform_kind is PlatformKind.WINDOWS:
        return {"pywin32": "win32com.client", **packages}
    return packages


def apply_worker_log_line(item: JobItemState, line: str, moment_s: float) -> None:
    """Apply a single worker stdout line onto `item` (caller holds lock)."""
    sub = parse_sub_line(line)
    if sub is not None:
        item.sub_progress = record_sub_progress(
            item.sub_progress,
            step=item.progress.step,
            done=sub[0],
            total=sub[1],
            moment_s=moment_s,
        )
        return
    if not line.startswith(INTERNAL_PREFIXES):
        item.log.append(line)
    step_match = STEP_LINE_RE.match(line)
    if step_match is not None:
        step_num, total_num = int(step_match.group(1)), int(step_match.group(2))
        item.progress = ItemProgress(step_num, total_num, step_match.group(3))
        item.step_times.append(StepArrival(step_num, total_num, moment_s))
        del item.step_times[:-MAX_STEP_MARKS]
        return
    _apply_control_line(item, line)


def _parse_budget_control(raw_body: str) -> BudgetStep | None:
    parsed = parse_budget_line(raw_body)
    if parsed is not None:
        return parsed
    parts = raw_body.strip().split()
    if len(parts) == 2 and parts[0] == "word_generic" and parts[1].isdigit():
        return parse_budget_line(
            json.dumps({"kind": "word_generic", "step": int(parts[1])})
        )
    return None


def _apply_control_line(item: JobItemState, line: str) -> None:
    if line.startswith("[modes] "):
        item.detected_modes = line[len("[modes] ") :].split(",")
    elif line.startswith(("[budget] ", "[BUDGET] ")):
        parsed = _parse_budget_control(line[len("[budget] ") :])
        if parsed is not None:
            item.budget_steps[parsed.step] = parsed
    elif line.startswith("[stats] "):
        _record_slide_stats(item, line[len("[stats] ") :])
    elif line.startswith("[pptpid] "):
        raw_pid = line[len("[pptpid] ") :].strip()
        if is_ppt_source(item.name) and PID_RE.fullmatch(raw_pid) and int(raw_pid) > 0:
            item.ppt_pid = int(raw_pid)
    elif line.strip() == "[pptquit]":
        item.ppt_quit = True


def _record_slide_stats(item: JobItemState, raw_json: str) -> None:
    if not is_slide_source(item.name):
        return
    try:
        parsed: object = json.loads(raw_json)
    except (ValueError, RecursionError):
        return
    if (
        isinstance(parsed, dict)
        and parsed.get("kind") in ("ppt", "pdf")
        and extract_features_from_mapping(parsed) is not None
    ):
        item.stats = {key: parsed[key] for key in ("kind", "pages", "size")}


def write_owner_marker(directory: Path, *, pid: int | None = None) -> None:
    """Write `owner.json` inside a temporary staging directory for orphan cleanup."""
    owner_pid = os.getpid() if pid is None else pid
    payload = json.dumps({"app": "wechat-workbench", "pid": owner_pid})
    (directory / "owner.json").write_text(payload, encoding="utf-8")


def read_metadata_file(
    metadata_path: Path, existing_warnings: Sequence[str]
) -> tuple[dict[str, object], str | None]:
    """Read worker metadata JSON file, returning a warning when unreadable."""
    try:
        parsed: object = json.loads(metadata_path.read_text(encoding="utf-8"))
        if not isinstance(parsed, dict):
            raise ValueError("not an object")
        return {str(k): v for k, v in parsed.items()}, None
    except (OSError, ValueError):
        if any("标题等信息未能写出" in line for line in existing_warnings):
            return {}, None
        return (
            {},
            "[warn] 未能读取标题等信息：标题请手动填写，自检与文末三表的处理情况无法显示",
        )
