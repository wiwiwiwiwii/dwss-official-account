"""Background auto-update orchestration service (`UpdaterService`).

Handles 24-hour throttled startup checks (waiting for startup readiness so launch
is never blocked), manual checks, version skipping persisted to `update-state.json`,
manifest validation via `domain.job_policy`, staged artifact downloads with byte
progress and SHA-256 verification, and graceful fallback to `release_url`.
"""

from __future__ import annotations

import hmac
import json
import os
import threading
import time
from collections.abc import Callable, Mapping
from dataclasses import dataclass, replace
from pathlib import Path

from report_to_wechat import APP_VERSION
from report_to_wechat.adapters.github_release import (
    ManifestUnavailableError,
    compute_file_sha256,
)
from report_to_wechat.app.ports import (
    FetchedManifest,
    PlatformKind,
    UpdateError,
    UpdateFetcher,
    UpdateState,
    UpdateStatus,
)
from report_to_wechat.domain.job_policy import (
    UPDATE_RELEASE_TAG_PREFIX,
    ManifestValidationError,
    PlatformAsset,
    UpdateManifest,
    is_valid_single_line,
    sanitize_release_page_url,
    validate_update_manifest,
)
from report_to_wechat.domain.version import is_newer_version, parse_version

DEFAULT_CHECK_INTERVAL_S = 24 * 3600.0
DEFAULT_CHECK_TIMEOUT_S = 10.0
DEFAULT_DOWNLOAD_TIMEOUT_S = 600.0
MAX_VERSION_LEN = 64


class UpdateBusyError(UpdateError):
    """Raised when update download is refused because a conversion/install is active."""


@dataclass(frozen=True, slots=True)
class UpdaterConfig:
    """Configuration values for `UpdaterService`."""

    platform_kind: PlatformKind
    state_file: Path
    staging_dir: Path
    current_version: str = APP_VERSION
    check_interval_s: float = DEFAULT_CHECK_INTERVAL_S
    check_timeout_s: float = DEFAULT_CHECK_TIMEOUT_S
    download_timeout_s: float = DEFAULT_DOWNLOAD_TIMEOUT_S


@dataclass(frozen=True, slots=True)
class _PersistedState:
    last_checked_utc: float | None = None
    skipped_version: str | None = None


@dataclass(frozen=True, slots=True)
class _ValidatedBundle:
    manifest: UpdateManifest
    asset: PlatformAsset
    manifest_json: str
    signature_text: str
    expected_tag: str


def _load_persisted_state(path: Path) -> _PersistedState:
    try:
        raw: object = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return _PersistedState()
    if not isinstance(raw, dict):
        return _PersistedState()
    raw_ts = raw.get("last_checked_utc")
    last_checked = (
        float(raw_ts)
        if isinstance(raw_ts, (int, float)) and not isinstance(raw_ts, bool)
        else None
    )
    raw_skip = raw.get("skipped_version")
    skipped = (
        raw_skip.strip()
        if isinstance(raw_skip, str)
        and raw_skip.strip()
        and is_valid_single_line(raw_skip)
        and len(raw_skip) <= MAX_VERSION_LEN
        else None
    )
    return _PersistedState(last_checked_utc=last_checked, skipped_version=skipped)


def _save_persisted_state(path: Path, state: _PersistedState) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(".json.tmp")
    payload: dict[str, float | str | None] = {
        "last_checked_utc": state.last_checked_utc,
        "skipped_version": state.skipped_version,
    }
    temp.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    os.replace(temp, path)


def _fallback_release_from_fetched(
    fetched: FetchedManifest,
    raw: Mapping[str, object],
    current_version: str,
) -> tuple[str, str, str] | None:
    tag = fetched.release_tag.strip()
    if (
        not tag
        or parse_version(tag) is None
        or not is_newer_version(tag, current_version)
    ):
        return None
    raw_notes = raw.get("notes")
    notes = raw_notes if isinstance(raw_notes, str) else ""
    raw_url = fetched.release_url or f"{UPDATE_RELEASE_TAG_PREFIX}{tag}"
    return tag, sanitize_release_page_url(raw_url), notes


class UpdaterService:
    """Thread-safe service coordinating update checks, skips, and staged downloads."""

    def __init__(
        self,
        fetcher: UpdateFetcher,
        config: UpdaterConfig,
        *,
        is_busy: Callable[[], bool] | None = None,
        clock: Callable[[], float] = time.time,
    ) -> None:
        self._fetcher = fetcher
        self._config = config
        self._is_busy: Callable[[], bool] = (
            (lambda: False) if is_busy is None else is_busy
        )
        self._clock = clock
        self._lock = threading.Lock()
        self._persisted = _load_persisted_state(config.state_file)
        self._bundle: _ValidatedBundle | None = None
        self._worker: threading.Thread | None = None
        self._op_gen = 0
        self._check_manual = False
        self._status = UpdateStatus(
            state=UpdateState.IDLE,
            current_version=config.current_version,
            skipped_version=self._persisted.skipped_version,
        )

    def get_status(self) -> UpdateStatus:
        """Return a snapshot of current update state without triggering network I/O."""
        with self._lock:
            return self._status

    def should_auto_check(self) -> bool:
        """Return True when no check has succeeded within the configured 24h window."""
        with self._lock:
            last = self._persisted.last_checked_utc
        if last is None:
            return True
        return (self._clock() - last) >= self._config.check_interval_s

    def maybe_schedule_background_check(
        self, *, startup_ready: threading.Event | None = None
    ) -> bool:
        """Start a throttled background check after startup readiness; returns True if scheduled."""
        if not self.should_auto_check():
            return False

        def runner() -> None:
            if startup_ready is not None:
                startup_ready.wait(timeout=30.0)
            self.check_sync(manual=False)

        with self._lock:
            if self._status.state in (UpdateState.CHECKING, UpdateState.DOWNLOADING):
                return False
            thread = threading.Thread(target=runner, daemon=True)
            self._worker = thread
            thread.start()
        return True

    def check_now(self) -> UpdateStatus:
        """Trigger an asynchronous update check immediately, ignoring the 24h throttle."""
        with self._lock:
            if self._status.state is UpdateState.CHECKING:
                self._check_manual = True
                return self._status
            if self._status.state is UpdateState.DOWNLOADING:
                return self._status
            self._bundle = None
            self._check_manual = True
            self._op_gen += 1
            gen = self._op_gen
            self._status = replace(self._status, state=UpdateState.CHECKING, error=None)
            thread = threading.Thread(
                target=self._run_check_gen,
                args=(gen,),
                kwargs={"manual": True},
                daemon=True,
            )
            self._worker = thread
            thread.start()
            return self._status

    def check_sync(self, *, manual: bool = True) -> UpdateStatus:
        """Perform a synchronous check against `releases/latest` and update status."""
        with self._lock:
            if self._status.state is UpdateState.DOWNLOADING:
                return self._status
            self._bundle = None
            self._check_manual = manual
            self._op_gen += 1
            gen = self._op_gen
            self._status = replace(self._status, state=UpdateState.CHECKING, error=None)
        return self._run_check_gen(gen, manual=manual)

    def _run_check_gen(self, gen: int, *, manual: bool) -> UpdateStatus:
        try:
            fetched = self._fetcher.fetch_manifest(
                timeout_s=self._config.check_timeout_s
            )
        except ManifestUnavailableError as exc:
            return self._handle_manifest_unavailable(exc, gen=gen)
        except UpdateError as exc:
            return self._handle_check_error(str(exc), manual=manual, gen=gen)
        return self._apply_fetched_manifest(fetched, manual=manual, gen=gen)

    def _record_checked_time(self) -> str | None:
        next_state = replace(self._persisted, last_checked_utc=self._clock())
        self._persisted = next_state
        try:
            _save_persisted_state(self._config.state_file, next_state)
        except OSError:
            pass_io = True
            _ = pass_io
        return self._persisted.skipped_version

    def _handle_manifest_unavailable(
        self, exc: ManifestUnavailableError, *, gen: int
    ) -> UpdateStatus:
        release = exc.release
        with self._lock:
            if gen != self._op_gen:
                return self._status
            skipped = self._record_checked_time()
            self._bundle = None
            if parse_version(release.tag) is not None and is_newer_version(
                release.tag, self._config.current_version
            ):
                self._status = UpdateStatus(
                    state=UpdateState.AVAILABLE,
                    current_version=self._config.current_version,
                    latest_version=release.tag,
                    release_url=release.release_url,
                    notes=release.notes,
                    skipped_version=skipped,
                )
            else:
                self._status = UpdateStatus(
                    state=UpdateState.UP_TO_DATE,
                    current_version=self._config.current_version,
                    latest_version=release.tag,
                    release_url=release.release_url,
                    skipped_version=skipped,
                )
            return self._status

    def _handle_check_error(
        self, message: str, *, manual: bool, gen: int
    ) -> UpdateStatus:
        with self._lock:
            if gen != self._op_gen:
                return self._status
            report_error = manual or self._check_manual
            self._status = UpdateStatus(
                state=UpdateState.ERROR if report_error else UpdateState.IDLE,
                current_version=self._config.current_version,
                skipped_version=self._persisted.skipped_version,
                error=message if report_error else None,
            )
            return self._status

    def _apply_fetched_manifest(
        self, fetched: FetchedManifest, *, manual: bool, gen: int
    ) -> UpdateStatus:
        tag = fetched.release_tag.strip()
        if (
            tag
            and parse_version(tag) is not None
            and not is_newer_version(tag, self._config.current_version)
        ):
            with self._lock:
                if gen != self._op_gen:
                    return self._status
                skipped = self._record_checked_time()
                self._bundle = None
                self._status = UpdateStatus(
                    state=UpdateState.UP_TO_DATE,
                    current_version=self._config.current_version,
                    latest_version=tag,
                    release_url=(
                        sanitize_release_page_url(fetched.release_url)
                        if fetched.release_url
                        else None
                    ),
                    skipped_version=skipped,
                )
                return self._status
        try:
            parsed_obj: object = json.loads(fetched.manifest_json)
        except ValueError as exc:
            return self._handle_check_error(
                f"更新清单 JSON 无效：{exc}", manual=manual, gen=gen
            )
        if not isinstance(parsed_obj, dict):
            return self._handle_check_error(
                "更新清单不是 JSON 对象。", manual=manual, gen=gen
            )
        return self._validate_and_store_manifest(
            parsed_obj, fetched, manual=manual, gen=gen
        )

    def _validate_and_store_manifest(
        self,
        parsed_obj: Mapping[str, object],
        fetched: FetchedManifest,
        *,
        manual: bool,
        gen: int,
    ) -> UpdateStatus:
        expected_tag = fetched.release_tag.strip()
        try:
            manifest = validate_update_manifest(
                parsed_obj,
                current_version=self._config.current_version,
                expected_tag=expected_tag or None,
                platform=self._config.platform_kind.value,
            )
        except ManifestValidationError as exc:
            fallback = _fallback_release_from_fetched(
                fetched, parsed_obj, self._config.current_version
            )
            if fallback is not None:
                return self._set_fallback_available(*fallback, gen=gen)
            return self._handle_check_error(str(exc), manual=manual, gen=gen)
        asset = manifest.assets[self._config.platform_kind.value]
        raw_url = fetched.release_url or f"{UPDATE_RELEASE_TAG_PREFIX}{expected_tag}"
        release_url = sanitize_release_page_url(raw_url)
        with self._lock:
            if gen != self._op_gen:
                return self._status
            skipped = self._record_checked_time()
            self._bundle = _ValidatedBundle(
                manifest=manifest,
                asset=asset,
                manifest_json=fetched.manifest_json,
                signature_text=fetched.signature_text,
                expected_tag=expected_tag,
            )
            self._status = UpdateStatus(
                state=UpdateState.AVAILABLE,
                current_version=self._config.current_version,
                latest_version=manifest.version,
                release_url=release_url,
                notes=manifest.notes,
                skipped_version=skipped,
                total_bytes=asset.size_bytes,
                expected_tag=expected_tag,
            )
            return self._status

    def _set_fallback_available(
        self, tag: str, release_url: str, notes: str, *, gen: int
    ) -> UpdateStatus:
        with self._lock:
            if gen != self._op_gen:
                return self._status
            skipped = self._record_checked_time()
            self._bundle = None
            self._status = UpdateStatus(
                state=UpdateState.AVAILABLE,
                current_version=self._config.current_version,
                latest_version=tag,
                release_url=release_url,
                notes=notes,
                skipped_version=skipped,
            )
            return self._status

    def skip_version(self, version: str) -> UpdateStatus:
        """Persist `skipped_version` in `update-state.json` and return updated status."""
        cleaned = version.strip()
        if (
            not cleaned
            or not is_valid_single_line(cleaned)
            or len(cleaned) > MAX_VERSION_LEN
        ):
            raise ValueError("版本号格式无效。")
        with self._lock:
            next_state = replace(self._persisted, skipped_version=cleaned)
            try:
                _save_persisted_state(self._config.state_file, next_state)
            except OSError as exc:
                raise UpdateError(f"无法保存暂不提示状态：{exc}") from exc
            self._persisted = next_state
            self._status = replace(self._status, skipped_version=cleaned)
            return self._status

    def start_download(self) -> UpdateStatus:
        """Start asynchronous download of the validated platform asset."""
        if self._is_busy():
            raise UpdateBusyError("当前正在转换或安装依赖，请等待完成后再更新。")
        with self._lock:
            if self._status.state is UpdateState.CHECKING:
                raise UpdateBusyError("正在检查更新，请等待完成后再下载。")
            if self._status.state is UpdateState.DOWNLOADING:
                return self._status
            bundle = self._bundle
            if bundle is None:
                raise UpdateError(
                    "当前没有可下载的已签名更新包，请前往发布页手动下载。"
                )
            self._op_gen += 1
            gen = self._op_gen
            self._status = replace(
                self._status,
                state=UpdateState.DOWNLOADING,
                progress_bytes=0,
                total_bytes=bundle.asset.size_bytes,
                staged_artifact_path=None,
                manifest_json=None,
                signature_text=None,
                error=None,
            )
            thread = threading.Thread(
                target=self._download_worker, args=(bundle, gen), daemon=True
            )
            self._worker = thread
            thread.start()
            return self._status

    def _download_worker(self, bundle: _ValidatedBundle, gen: int) -> None:
        dest = self._config.staging_dir / bundle.asset.filename
        written_path: Path | None = None

        def on_progress(done: int, total: int) -> None:
            with self._lock:
                if self._op_gen == gen:
                    self._status = replace(
                        self._status, progress_bytes=done, total_bytes=total
                    )

        try:
            written_path = self._fetcher.download_asset(
                bundle.asset.url,
                dest,
                expected_size_bytes=bundle.asset.size_bytes,
                on_progress=on_progress,
                timeout_s=self._config.download_timeout_s,
            )
            self._verify_staged_file(written_path, bundle.asset)
        except (UpdateError, OSError) as exc:
            if written_path is not None:
                try:
                    written_path.unlink(missing_ok=True)
                except OSError:
                    pass_cleanup = True
                    _ = pass_cleanup
            with self._lock:
                if self._op_gen == gen:
                    self._status = replace(
                        self._status,
                        state=UpdateState.ERROR,
                        staged_artifact_path=None,
                        error=str(exc),
                    )
            return
        with self._lock:
            if self._op_gen != gen:
                return
            self._status = replace(
                self._status,
                state=UpdateState.READY,
                progress_bytes=bundle.asset.size_bytes,
                total_bytes=bundle.asset.size_bytes,
                staged_artifact_path=str(written_path),
                manifest_json=bundle.manifest_json,
                signature_text=bundle.signature_text,
                expected_tag=bundle.expected_tag,
                error=None,
            )

    def _verify_staged_file(self, staged: Path, asset: PlatformAsset) -> None:
        actual_size = staged.stat().st_size
        if actual_size != asset.size_bytes:
            raise UpdateError(
                f"更新包大小校验失败：期望 {asset.size_bytes} 字节，实际 {actual_size} 字节。"
            )
        actual_sha = compute_file_sha256(staged)
        if not hmac.compare_digest(actual_sha, asset.sha256):
            raise UpdateError("更新包 SHA-256 校验失败，已自动清理临时文件。")

    def wait_idle(self, timeout_s: float = 5.0) -> None:
        """Wait for any running background check or download thread to finish."""
        with self._lock:
            worker = self._worker
        if worker is not None and worker.is_alive():
            worker.join(timeout=timeout_s)
