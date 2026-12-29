"""Frozen cross-module contracts, DTOs, errors, and consumer-owned Protocols.

This module sits below adapters and application orchestration: adapters may
import frozen types and Protocols from here, while `ports.py` never imports
`adapters` or `app.composition`.
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from enum import StrEnum
from pathlib import Path
from types import MappingProxyType, TracebackType
from typing import Protocol


class ConversionError(RuntimeError):
    """Base error raised when a document conversion fails."""


class CommentVerificationError(ConversionError):
    """Error raised when Word comments cannot be deleted or verified as zero."""


class SlideError(ConversionError):
    """Error raised when PDF/PPT/PPTX inspection, export, or rendering fails."""


class UpdateError(RuntimeError):
    """Error raised when update checking, manifest validation, or download fails."""


class PlatformKind(StrEnum):
    """Supported desktop target platforms matching manifest asset keys."""

    WINDOWS = "windows-x64"
    MACOS = "macos-arm64"


class ReportKind(StrEnum):
    """User-visible report title and classification kinds."""

    AUTO = "自动"
    COMMENT = "点评"
    DEEP = "深度"
    WEEKLY = "周报"


class ConversionMode(StrEnum):
    """Supported conversion pipeline mode identifiers."""

    AUTO = "auto"
    SLIDES = "slides"
    SUMMARY = "summary"
    BODY = "body"
    WEEKLY = "weekly"


class UpdateState(StrEnum):
    """Lifecycle states for background update checking and staging."""

    IDLE = "idle"
    CHECKING = "checking"
    AVAILABLE = "available"
    UP_TO_DATE = "up_to_date"
    DOWNLOADING = "downloading"
    READY = "ready"
    ERROR = "error"


@dataclass(frozen=True, slots=True)
class AppPaths:
    """Resolved cross-platform persistence directories and files."""

    config_dir: Path
    data_dir: Path
    settings_file: Path
    eta_file: Path
    window_file: Path
    update_state_file: Path
    logs_dir: Path
    legacy_eta_file: Path


@dataclass(frozen=True, slots=True)
class DependencyRow:
    """Single environment dependency status row exposed by `/api/status`."""

    name: str
    ok: bool
    detail: str
    installable: bool = False
    optional: bool = False
    needed_for: str | None = None
    note: str | None = None

    def to_dict(self) -> dict[str, str | bool]:
        """Serialize to the JSON wire shape consumed by the web UI."""
        payload: dict[str, str | bool] = {
            "name": self.name,
            "ok": self.ok,
            "detail": self.detail,
            "installable": self.installable,
        }
        if self.optional:
            payload["optional"] = True
        if self.needed_for is not None:
            payload["needed_for"] = self.needed_for
        if self.note is not None:
            payload["note"] = self.note
        return payload


@dataclass(frozen=True, slots=True)
class TitleOptions:
    """User-configured title assembly options persisted in `settings.json`."""

    prefix: str = "【东吴商社】"
    include_subtitle: bool = True
    subtitle_sep: str = " | "
    include_type: bool = True
    type_sep: str = "："


@dataclass(frozen=True, slots=True)
class JobItemSpec:
    """Validated input item queued for conversion (path or staged upload)."""

    name: str
    source_path: Path | None = None
    upload_id: str | None = None


@dataclass(frozen=True, slots=True)
class ConversionRequest:
    """Parameters handed to a Word or slide conversion pipeline."""

    source_path: Path
    output_path: Path
    modes: tuple[str, ...]
    metadata_path: Path | None = None
    include_toc: bool = False
    forecast_tables: bool = False
    engine_root: Path | None = None


@dataclass(frozen=True, slots=True)
class ConversionOutcome:
    """Result summary emitted after writing a converted WeChat HTML file."""

    html_path: Path
    metadata_path: Path | None
    html_bytes: int
    warnings: tuple[str, ...] = ()


@dataclass(frozen=True, slots=True)
class FailedBlockLocator:
    """Minimal locator fields needed to find a failed block's Word page numbers."""

    idx: int
    opening: str


@dataclass(frozen=True, slots=True)
class WordProbeResult:
    """Result of exporting a Word source into a validated `.docx` inspection probe."""

    docx_path: Path
    page1_para_count: int | None = None
    toc_pages: Mapping[str, int] = field(default_factory=lambda: MappingProxyType({}))

    def __post_init__(self) -> None:
        object.__setattr__(self, "toc_pages", MappingProxyType(dict(self.toc_pages)))


@dataclass(frozen=True, slots=True)
class WordHtmlExportResult:
    """Result of exporting a Word document to filtered HTML."""

    html_path: Path
    toc_pages: Mapping[str, int] = field(default_factory=lambda: MappingProxyType({}))

    def __post_init__(self) -> None:
        object.__setattr__(self, "toc_pages", MappingProxyType(dict(self.toc_pages)))


@dataclass(frozen=True, slots=True)
class SlideExportOutcome:
    """Result of exporting a `.ppt`/`.pptx` file to PDF via PowerPoint."""

    pdf_path: Path
    exported_at_monotonic: float
    ppt_pid: int | None = None
    ppt_quit: bool = False
    warnings: tuple[str, ...] = ()


@dataclass(frozen=True, slots=True)
class PlatformAsset:
    """Single platform release asset entry inside `update-manifest.json`."""

    filename: str
    url: str
    sha256: str
    size_bytes: int


@dataclass(frozen=True, slots=True)
class UpdateManifest:
    """Parsed `update-manifest.json` release descriptor."""

    version: str
    tag: str
    notes: str
    published_at: str
    assets: dict[str, PlatformAsset]


@dataclass(frozen=True, slots=True)
class FetchedManifest:
    """Signed release manifest paired with its independently fetched GitHub tag."""

    manifest_json: str
    signature_text: str
    release_tag: str
    release_url: str | None = None


@dataclass(frozen=True, slots=True)
class UpdateStatus:
    """Snapshot returned by `GET /api/update` and update POST endpoints."""

    state: UpdateState
    current_version: str
    latest_version: str | None = None
    release_url: str | None = None
    notes: str = ""
    skipped_version: str | None = None
    progress_bytes: int = 0
    total_bytes: int = 0
    staged_artifact_path: str | None = None
    manifest_json: str | None = None
    signature_text: str | None = None
    expected_tag: str | None = None
    error: str | None = None

    def to_dict(self) -> dict[str, str | int | None]:
        """Serialize to the frozen `/api/update` JSON wire shape."""
        return {
            "state": self.state.value,
            "current_version": self.current_version,
            "latest_version": self.latest_version,
            "release_url": self.release_url,
            "notes": self.notes,
            "skipped_version": self.skipped_version,
            "progress_bytes": self.progress_bytes,
            "total_bytes": self.total_bytes,
            "staged_artifact_path": self.staged_artifact_path,
            "manifest_json": self.manifest_json,
            "signature_text": self.signature_text,
            "expected_tag": self.expected_tag,
            "error": self.error,
        }


@dataclass(frozen=True, slots=True)
class ReadyPayload:
    """Startup JSON written atomically to `--ready-file` (never logged)."""

    url: str
    port: int
    token: str
    pid: int
    version: str

    def to_dict(self) -> dict[str, str | int]:
        """Serialize to the frozen `--ready-file` JSON object."""
        return {
            "url": self.url,
            "port": self.port,
            "token": self.token,
            "pid": self.pid,
            "version": self.version,
        }


@dataclass(frozen=True, slots=True)
class FontSpec:
    """Resolved regular and bold CJK font paths for Pillow image rendering."""

    regular: Path
    bold: Path
    family_name: str


LogCallback = Callable[[str], None]
CancelPredicate = Callable[[], bool]
ProgressCallback = Callable[[int, int], None]


class PlatformHost(Protocol):
    """OS-specific process, Office discovery, path, and alert operations."""

    @property
    def platform_kind(self) -> PlatformKind:
        """Target platform key (`windows-x64` or `macos-arm64`)."""
        ...

    @property
    def word_installed(self) -> bool:
        """Whether Microsoft Word desktop is installed on this host."""
        ...

    def app_paths(self) -> AppPaths:
        """Return resolved application persistence paths."""
        ...

    def office_dependency_rows(self) -> list[DependencyRow]:
        """Inspect installed Office desktop apps and return status rows."""
        ...

    def kill_process_tree(self, pid: int) -> None:
        """Terminate a conversion worker process and its child processes."""
        ...

    def reap_word_instance(self, marker_token: str) -> None:
        """Reap a worker-owned Word instance identified by its window marker."""
        ...

    def wait_powerpoint_exit(self, pid: int, is_cancelled: CancelPredicate) -> bool:
        """Wait for a quitting PowerPoint PID; return True once exited."""
        ...

    def kill_powerpoint_process(self, pid: int) -> None:
        """Terminate an owned headless PowerPoint process if safe to do so."""
        ...

    def accessible_path(self, path: Path) -> Path:
        """Normalize long/platform-specific paths for safe local file access."""
        ...

    def collect_diagnostic_env_lines(self) -> list[str]:
        """Collect redacted host diagnostic lines for error reports."""
        ...

    def show_alert(self, title: str, message: str) -> None:
        """Display a native user alert dialog when running interactively."""
        ...


class DocKindClassifier(Protocol):
    """Classifier signature matching `adapters.ooxml.classify_docx_kind`."""

    def __call__(
        self,
        headers: Sequence[str],
        titles: Sequence[str],
        *,
        has_body_headings: bool,
    ) -> tuple[str, str]: ...


class WordDocumentHost(Protocol):
    """Narrow consumer-owned desktop Word host contract (context manager)."""

    def __enter__(self) -> WordDocumentHost:
        """Start or acquire the desktop Word host session."""
        ...

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        """Release open documents and close the Word host session tolerantly."""
        ...

    def create_docx_probe(
        self,
        src: Path,
        dst: Path,
        *,
        toc_bookmarks: Sequence[str] = (),
    ) -> WordProbeResult:
        """Export `src` as a validated `.docx` probe with page-1 bookmark and optional TOC pages."""
        ...

    def export_html(
        self,
        src: Path,
        dst: Path,
        *,
        image_ppi: int,
        toc_bookmarks: Sequence[str] = (),
        relinked: Path | None = None,
    ) -> WordHtmlExportResult:
        """Export `src` (or `relinked` copy) to filtered HTML and resolve live `toc_bookmarks`."""
        ...

    def locate_failed_blocks(
        self,
        src: Path,
        locators: Sequence[FailedBlockLocator],
    ) -> dict[int, list[int]]:
        """Locate Word physical page numbers for failed blocks; degrades to `{}`."""
        ...


WordHostFactory = Callable[[int, str, LogCallback], WordDocumentHost]


class SlideExporter(Protocol):
    """Platform adapter exporting `.ppt`/`.pptx` presentations to PDF."""

    def is_available(self) -> bool:
        """Return True when desktop PowerPoint is installed and reachable."""
        ...

    def export_to_pdf(
        self,
        source: Path,
        target_pdf: Path,
        *,
        on_log: LogCallback,
        timeout_s: float,
    ) -> SlideExportOutcome:
        """Export a presentation to PDF within `timeout_s`; raises SlideError."""
        ...

    def cleanup_orphans(self, *, on_log: LogCallback) -> None:
        """Clean up temporary PowerPoint documents left by terminated workers."""
        ...


class DesktopWindow(Protocol):
    """Abstraction over Tauri shell hosting or system browser launch."""

    def open_url(self, url: str) -> None:
        """Open the workbench URL in the active desktop surface."""
        ...

    def is_shell_managed(self) -> bool:
        """Return True when lifecycle is supervised by the Rust Tauri shell."""
        ...


class FontResolver(Protocol):
    """Resolves platform CJK fonts (Microsoft YaHei on Windows, PingFang/Heiti on macOS)."""

    def resolve_cjk_fonts(self) -> FontSpec:
        """Locate regular and bold CJK font files for Pillow rendering."""
        ...


class UpdateFetcher(Protocol):
    """Fetches signed release manifests and downloads staged update artifacts."""

    def fetch_manifest(self, *, timeout_s: float) -> FetchedManifest:
        """Fetch signed manifest payload and independent release tag from `releases/latest`."""
        ...

    def download_asset(
        self,
        url: str,
        dest: Path,
        *,
        expected_size_bytes: int,
        on_progress: ProgressCallback,
        timeout_s: float,
    ) -> Path:
        """Download an allowlisted release asset to `dest` with progress updates."""
        ...
