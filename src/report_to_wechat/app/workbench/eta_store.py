"""Versioned two-bucket `eta-k.json` persistence adapter for `Workbench`.

Reads and writes `AppPaths.eta_file` using `domain.eta` (`model_version = 3`,
two-bucket `EtaHistory(word, slides)`), discarding v2 or mismatched files and
removing legacy `eta.json` on startup. All paths are injected via `AppPaths` so
tests never touch real user directories.
"""

from __future__ import annotations

import os
import secrets
import threading
from collections.abc import Sequence
from pathlib import Path

from report_to_wechat.app.ports import PlatformKind
from report_to_wechat.domain.eta import (
    ETA_STORE_LIMIT_BYTES,
    MACOS_ETA_PROFILE,
    WINDOWS_ETA_PROFILE,
    EtaHistory,
    EtaItemSnapshot,
    EtaProfile,
    empty_eta_history,
    learn_k,
    parse_eta_history,
    serialize_eta_history,
)


def resolve_eta_profile(
    platform_kind: PlatformKind, explicit: EtaProfile | None = None
) -> EtaProfile:
    """Return `explicit` profile when supplied, else the default profile for `platform_kind`."""
    if explicit is not None:
        return explicit
    return (
        WINDOWS_ETA_PROFILE
        if platform_kind is PlatformKind.WINDOWS
        else MACOS_ETA_PROFILE
    )


class EtaStore:
    """Thread-safe cache and atomic file store for two-bucket machine ETA speed factors."""

    def __init__(
        self,
        eta_file: Path,
        *,
        legacy_eta_file: Path | None = None,
        profile: EtaProfile | None = None,
    ) -> None:
        self._eta_file = eta_file
        self._legacy_eta_file = legacy_eta_file
        self._profile = MACOS_ETA_PROFILE if profile is None else profile
        self._lock = threading.Lock()
        self._cached: EtaHistory | None = None

    @property
    def profile(self) -> EtaProfile:
        """Platform ETA workload and residual profile wired into this store."""
        return self._profile

    def remove_legacy_file(self) -> None:
        """Delete legacy `eta.json` left by older versions (best-effort)."""
        if self._legacy_eta_file is None:
            return
        try:
            self._legacy_eta_file.unlink(missing_ok=True)
        except OSError:
            return

    def load(self) -> EtaHistory:
        """Return cached or freshly loaded two-bucket machine-factor history."""
        with self._lock:
            if self._cached is not None:
                return self._cached
        loaded = self._read_from_disk()
        with self._lock:
            if self._cached is None:
                self._cached = loaded
            return self._cached

    def _read_from_disk(self) -> EtaHistory:
        try:
            with self._eta_file.open("rb") as handle:
                raw = handle.read(ETA_STORE_LIMIT_BYTES + 1)
        except OSError:
            return empty_eta_history()
        return parse_eta_history(raw, max_bytes=ETA_STORE_LIMIT_BYTES)

    def _write_to_disk(self, history: EtaHistory) -> None:
        temp = self._eta_file.with_name(
            f".{self._eta_file.name}.{os.getpid()}.{secrets.token_hex(6)}.tmp"
        )
        try:
            self._eta_file.parent.mkdir(parents=True, exist_ok=True)
            temp.write_text(serialize_eta_history(history), encoding="utf-8")
            os.replace(temp, self._eta_file)
        except OSError:
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                return

    def learn_and_save(
        self,
        item: EtaItemSnapshot,
        finished_at_s: float,
        *,
        job_modes: Sequence[str] = (),
    ) -> EtaHistory:
        """Re-read latest disk history, update the matching bucket, and persist atomically."""
        with self._lock:
            disk_history = self._read_from_disk()
            base = (
                disk_history
                if (disk_history.word or disk_history.slides)
                else (self._cached or disk_history)
            )
            updated = learn_k(
                base,
                item,
                finished_at_s,
                job_modes=job_modes,
                profile=self._profile,
            )
            self._cached = updated
            if updated != base:
                self._write_to_disk(updated)
            return updated
