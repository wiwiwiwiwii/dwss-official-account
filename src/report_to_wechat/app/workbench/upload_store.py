"""Streaming disk-backed upload staging store (W3).

Streams HTTP uploads directly to session temporary files in 2 MiB chunks instead
of buffering up to 500 MB in Python memory, and immediately deletes each staged
file once a conversion item begins processing.
"""

from __future__ import annotations

import secrets
import shutil
import tempfile
import threading
import time
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol

from report_to_wechat.app.workbench.state import write_owner_marker
from report_to_wechat.domain.job_policy import MAX_FILE_BYTES, is_supported_source

DEFAULT_MAX_STAGED_BYTES = 500 * 1024 * 1024
UPLOAD_CHUNK_BYTES = 2 * 1024 * 1024


class ReadableStream(Protocol):
    """Minimal binary read protocol matching `http.server` `rfile` and `BytesIO`."""

    def read(self, size: int = -1) -> bytes:
        """Read up to `size` bytes."""
        ...


@dataclass(frozen=True, slots=True)
class StagedUpload:
    """Metadata for a single upload staged on disk."""

    upload_id: str
    name: str
    path: Path
    size_bytes: int
    created_monotonic: float


def validate_upload_filename(name: str) -> str:
    """Validate an uploaded filename against path traversal and supported suffixes."""
    if (
        not name
        or "/" in name
        or "\\" in name
        or Path(name).name != name
        or not is_supported_source(name)
    ):
        raise ValueError("仅支持 .doc / .docx / .pdf / .ppt / .pptx 文件。")
    return name


class UploadStore:
    """Thread-safe disk staging store for uploaded report files."""

    def __init__(
        self,
        *,
        max_file_bytes: int = MAX_FILE_BYTES,
        max_total_bytes: int = DEFAULT_MAX_STAGED_BYTES,
        chunk_bytes: int = UPLOAD_CHUNK_BYTES,
        monotonic_fn: Callable[[], float] = time.monotonic,
        temp_root: Path | None = None,
    ) -> None:
        self._max_file_bytes = max_file_bytes
        self._max_total_bytes = max_total_bytes
        self._chunk_bytes = chunk_bytes
        self._monotonic = monotonic_fn
        self._lock = threading.Lock()
        dir_arg = str(temp_root) if temp_root is not None else None
        self._root = Path(tempfile.mkdtemp(prefix="r2wx-uploads-", dir=dir_arg))
        write_owner_marker(self._root)
        self._items: dict[str, StagedUpload] = {}
        self._claimed: dict[str, StagedUpload] = {}
        self._reserved_bytes: int = 0
        self._pending_delete: dict[Path, int] = {}

    def _total_staged_bytes_locked(self) -> int:
        staged = sum(item.size_bytes for item in self._items.values())
        claimed = sum(item.size_bytes for item in self._claimed.values())
        pending = sum(self._pending_delete.values())
        return staged + claimed + self._reserved_bytes + pending

    def _retry_pending_deletions_locked(self) -> None:
        remaining: dict[Path, int] = {}
        for path, size_bytes in self._pending_delete.items():
            try:
                path.unlink(missing_ok=True)
            except OSError:
                remaining[path] = size_bytes
        self._pending_delete = remaining

    def _unlink_or_defer(self, path: Path, size_bytes: int) -> None:
        try:
            path.unlink(missing_ok=True)
        except OSError:
            with self._lock:
                self._pending_delete[path] = size_bytes

    def stage_stream(
        self,
        filename: str,
        stream: ReadableStream,
        content_length: int,
    ) -> StagedUpload:
        """Reserve bytes atomically, then stream `content_length` bytes directly to disk."""
        clean_name = validate_upload_filename(filename)
        if content_length <= 0:
            raise ValueError("文件为空。")
        if content_length > self._max_file_bytes:
            raise ValueError("请求或文件过大。")
        with self._lock:
            self._retry_pending_deletions_locked()
            if (
                self._total_staged_bytes_locked() + content_length
                > self._max_total_bytes
            ):
                raise ValueError("暂存文件超过 500 MB，请退出工作台后重新启动。")
            self._reserved_bytes += content_length
        upload_id = secrets.token_hex(12)
        target = self._root / f"{upload_id}{Path(clean_name).suffix.lower()}"
        try:
            self._write_stream_chunks(stream, target, content_length)
            staged = StagedUpload(
                upload_id=upload_id,
                name=clean_name,
                path=target,
                size_bytes=content_length,
                created_monotonic=self._monotonic(),
            )
            with self._lock:
                self._reserved_bytes -= content_length
                self._items[upload_id] = staged
            return staged
        except Exception:
            with self._lock:
                self._reserved_bytes -= content_length
            raise

    def _write_stream_chunks(
        self, stream: ReadableStream, target: Path, expected_bytes: int
    ) -> None:
        remaining = expected_bytes
        try:
            with target.open("wb") as handle:
                while remaining > 0:
                    chunk = stream.read(min(self._chunk_bytes, remaining))
                    if not chunk:
                        raise ValueError("文件未完整传输，请重新添加。")
                    handle.write(chunk)
                    remaining -= len(chunk)
        except Exception:
            self._unlink_or_defer(target, expected_bytes)
            raise

    def get(self, upload_id: str) -> StagedUpload | None:
        """Look up an unclaimed staged upload by ID without removing it."""
        with self._lock:
            return self._items.get(upload_id)

    def claim_many(self, upload_ids: Sequence[str]) -> dict[str, StagedUpload]:
        """Atomically transfer unique upload IDs to job ownership; reject duplicates/missing."""
        claimed: dict[str, StagedUpload] = {}
        with self._lock:
            seen: set[str] = set()
            for uid in upload_ids:
                if uid in seen:
                    raise ValueError("同一上传文件不能重复提交。")
                seen.add(uid)
                if uid not in self._items:
                    raise ValueError("上传已过期，请重新添加文件。")
            for uid in upload_ids:
                staged = self._items.pop(uid)
                self._claimed[uid] = staged
                claimed[uid] = staged
        return claimed

    def unclaim_many(self, upload_ids: Sequence[str]) -> None:
        """Return claimed upload IDs to unclaimed staging if job launch aborts."""
        with self._lock:
            for uid in upload_ids:
                staged = self._claimed.pop(uid, None)
                if staged is not None:
                    self._items[uid] = staged

    def release(self, upload_id: str) -> None:
        """Remove an unclaimed `upload_id` and immediately unlink its staged disk file."""
        with self._lock:
            removed = self._items.pop(upload_id, None)
        if removed is not None:
            self._unlink_or_defer(removed.path, removed.size_bytes)

    def release_claimed(self, upload_id: str) -> None:
        """Release a job-owned upload ID and unlink its staged file (deferring on lock error)."""
        with self._lock:
            removed = self._claimed.pop(upload_id, None)
            if removed is None:
                removed = self._items.pop(upload_id, None)
        if removed is not None:
            self._unlink_or_defer(removed.path, removed.size_bytes)

    def release_many(self, upload_ids: list[str]) -> None:
        """Release up to 60 unclaimed upload IDs cleanly."""
        for upload_id in upload_ids[:60]:
            self.release(upload_id)

    def prune_expired(self, now_monotonic: float, *, max_age_s: float = 7200.0) -> None:
        """Retry failed deletions and delete unclaimed uploads older than `max_age_s`."""
        with self._lock:
            self._retry_pending_deletions_locked()
            expired = [
                uid
                for uid, item in self._items.items()
                if now_monotonic - item.created_monotonic > max_age_s
            ]
        for uid in expired:
            self.release(uid)

    def close(self) -> None:
        """Delete all staged upload files and remove the session staging directory."""
        with self._lock:
            self._retry_pending_deletions_locked()
            self._items.clear()
            self._claimed.clear()
            self._pending_delete.clear()
        shutil.rmtree(self._root, ignore_errors=True)
