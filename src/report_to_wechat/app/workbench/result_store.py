"""Result HTML storage, zero-copy spill preparation, and global memory budgeting."""

from __future__ import annotations

import logging
import os
import secrets
import shutil
import tempfile
import threading
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, BinaryIO

if TYPE_CHECKING:
    from report_to_wechat.app.workbench.state import JobItemState, JobState

_LOGGER = logging.getLogger(__name__)
HTML_MEMORY_THRESHOLD_BYTES = 8 * 1024 * 1024
HTML_TOTAL_MEMORY_BUDGET_BYTES = 24 * 1024 * 1024


def create_spill_dir(
    temp_root: Path | None, owner_marker_writer: Callable[[Path], None]
) -> Path:
    """Create session result spill directory and stamp `owner.json`."""
    temp_arg = str(temp_root) if temp_root is not None else None
    directory = Path(tempfile.mkdtemp(prefix="r2wx-results-", dir=temp_arg))
    owner_marker_writer(directory)
    return directory


@dataclass(frozen=True, slots=True)
class PreparedHtmlPayload:
    """Result HTML prepared outside `Workbench.lock` as RAM bytes or a spilled file."""

    data: bytes | None
    spill_path: Path | None
    size_bytes: int


@dataclass(frozen=True, slots=True)
class HtmlResultSource:
    """Lock-free handle for streaming a finished result from RAM or an opened disk spill."""

    data: bytes | None = None
    spill_path: Path | None = None
    spill_file: BinaryIO | None = None

    def close(self) -> None:
        """Close any opened spill file descriptor."""
        if self.spill_file is not None:
            self.spill_file.close()


def prepare_html_payload_from_file(
    source: Path,
    *,
    spill_dir: Path | None,
    threshold_bytes: int = HTML_MEMORY_THRESHOLD_BYTES,
) -> PreparedHtmlPayload:
    """Prepare finished HTML outside locks, moving large outputs into `spill_dir` zero-copy."""
    file_size = source.stat().st_size
    if spill_dir is not None and file_size > threshold_bytes:
        spill_dir.mkdir(parents=True, exist_ok=True)
        spill = spill_dir / f"result-{secrets.token_hex(8)}.html"
        try:
            os.replace(source, spill)
        except OSError:
            shutil.copyfile(source, spill)
        return PreparedHtmlPayload(data=None, spill_path=spill, size_bytes=file_size)
    raw = source.read_bytes()
    return PreparedHtmlPayload(data=raw, spill_path=None, size_bytes=len(raw))


def resolve_html_result_source(
    jobs: Mapping[str, JobState], job_id: str, index: int
) -> tuple[str, HtmlResultSource | None]:
    """Resolve an item's HTML handle under lock, pinning spilled files via an open FD."""
    job = jobs.get(job_id)
    if job is None or not 0 <= index < len(job.items):
        return "missing", None
    item = job.items[index]
    if item.html_data is not None:
        return "ok", HtmlResultSource(data=item.html_data)
    if item.html_spill_path is not None:
        try:
            handle = item.html_spill_path.open("rb")
        except FileNotFoundError:
            return "missing", None
        return "ok", HtmlResultSource(
            spill_path=item.html_spill_path, spill_file=handle
        )
    return "pending", None


def retry_unlink_paths(paths: list[Path]) -> list[Path]:
    """Retry unlinking deferred spill files; return any paths still locked."""
    remaining: list[Path] = []
    for path in paths:
        try:
            path.unlink(missing_ok=True)
        except OSError:
            remaining.append(path)
    return remaining


def _ordered_in_memory_items(
    jobs: Mapping[str, JobState], last_job_id: str | None
) -> list[tuple[str, JobItemState, bytes]]:
    # Prefer spilling older superseded jobs before items in the latest job.
    ordered_jobs = [j for j in jobs.values() if j.job_id != last_job_id]
    latest = jobs.get(last_job_id) if last_job_id is not None else None
    if latest is not None:
        ordered_jobs.append(latest)
    return [
        (job.job_id, item, item.html_data)
        for job in ordered_jobs
        for item in job.items
        if item.html_data is not None
    ]


def _select_spill_candidates(
    jobs: Mapping[str, JobState],
    *,
    last_job_id: str | None,
    budget_bytes: int,
) -> list[tuple[str, JobItemState, bytes]]:
    in_memory = _ordered_in_memory_items(jobs, last_job_id)
    total = sum(len(entry[2]) for entry in in_memory)
    if total <= budget_bytes:
        return []
    candidates: list[tuple[str, JobItemState, bytes]] = []
    # Keep the newest item in RAM when possible, spilling oldest items first.
    for entry in in_memory[:-1]:
        if total <= budget_bytes:
            break
        candidates.append(entry)
        total -= len(entry[2])
    return candidates


def _write_spill_candidates(
    candidates: list[tuple[str, JobItemState, bytes]],
    spill_dir: Path,
) -> tuple[list[tuple[str, JobItemState, bytes, Path]], list[Path]]:
    try:
        spill_dir.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        _LOGGER.warning("创建结果溢写目录失败，跳过本次溢写：%s", exc)
        return [], []
    written: list[tuple[str, JobItemState, bytes, Path]] = []
    failed_unlinks: list[Path] = []
    for job_id, item, raw in candidates:
        spill = spill_dir / f"result-{secrets.token_hex(8)}.html"
        try:
            spill.write_bytes(raw)
        except OSError as exc:
            _LOGGER.warning("写入旧结果溢写文件失败，保留内存副本：%s", exc)
            try:
                spill.unlink(missing_ok=True)
            except OSError:
                failed_unlinks.append(spill)
            continue
        written.append((job_id, item, raw, spill))
    return written, failed_unlinks


def _commit_spilled_items(
    jobs: Mapping[str, JobState],
    written: list[tuple[str, JobItemState, bytes, Path]],
) -> tuple[int, list[Path]]:
    spilled = 0
    orphans: list[Path] = []
    for job_id, item, raw, spill in written:
        can_commit = (
            job_id in jobs and item.html_data is raw and item.html_spill_path is None
        )
        if can_commit:
            item.html_spill_path = spill
            item.html_data = None
            spilled += 1
        else:
            orphans.append(spill)
    return spilled, orphans


def enforce_html_memory_budget(
    lock: threading.RLock,
    jobs: Mapping[str, JobState],
    *,
    last_job_id: str | None,
    spill_dir: Path,
    budget_bytes: int = HTML_TOTAL_MEMORY_BUDGET_BYTES,
) -> tuple[int, list[Path]]:
    """Spill oldest in-memory `html_data` entries outside `lock`; return count and undeleted paths."""
    with lock:
        candidates = _select_spill_candidates(
            jobs, last_job_id=last_job_id, budget_bytes=budget_bytes
        )
    if not candidates:
        return 0, []
    written, failed_unlinks = _write_spill_candidates(candidates, spill_dir)
    if not written:
        return 0, failed_unlinks
    with lock:
        spilled, orphans = _commit_spilled_items(jobs, written)
    remaining = retry_unlink_paths(orphans + failed_unlinks)
    return spilled, remaining
