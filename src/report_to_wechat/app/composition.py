"""Application composition root — the ONLY module permitted to inspect `sys.platform`.

Resolves cross-platform persistence paths and wires concrete adapters and
application services into an immutable `AppContainer`. Adapter imports stay
lazy inside factory functions so `--worker` slide runs never eagerly load
Word/BeautifulSoup modules (W6).
"""

from __future__ import annotations

import os
import subprocess
import sys
import tempfile
import threading
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import (
    TYPE_CHECKING,
    Generic,
    Protocol,
    TypeVar,
    assert_never,
    runtime_checkable,
)

from report_to_wechat.app.ports import (
    AppPaths,
    DesktopWindow,
    FontResolver,
    LogCallback,
    PlatformHost,
    PlatformKind,
    SlideExporter,
    UpdateFetcher,
    WordDocumentHost,
    WordHostFactory,
)

if TYPE_CHECKING:
    from report_to_wechat.app.updater_service import UpdaterService
    from report_to_wechat.app.workbench import Workbench
    from report_to_wechat.domain.eta import EtaProfile

APP_DIR_NAME = "报告转公众号"


def _noop_log(_message: str) -> None:
    return None


@runtime_checkable
class _LivenessHost(Protocol):
    def is_process_alive(self, pid: int) -> bool: ...


def _cleanup_mac_word_orphans() -> None:
    from report_to_wechat.adapters.word_mac_applescript import cleanup_word_orphans

    cleanup_word_orphans(on_log=_noop_log)


def _cleanup_mac_ppt_orphans(slide_exporter: SlideExporter | None) -> None:
    exporter = (
        create_slide_exporter(PlatformKind.MACOS)
        if slide_exporter is None
        else slide_exporter
    )
    exporter.cleanup_orphans(on_log=_noop_log)


def _create_font_resolver(platform_kind: PlatformKind) -> FontResolver:
    from report_to_wechat.adapters.image_render import PlatformFontResolver

    return PlatformFontResolver(platform_kind)


def detect_platform_kind(platform_name: str | None = None) -> PlatformKind:
    """Map a Python `sys.platform` string to the frozen `PlatformKind` enum.

    Raises RuntimeError on unsupported operating systems.
    """
    current = sys.platform if platform_name is None else platform_name
    if current == "darwin":
        return PlatformKind.MACOS
    if current == "win32":
        return PlatformKind.WINDOWS
    raise RuntimeError(f"Unsupported platform: {current}")


def resolve_app_paths(
    platform_kind: PlatformKind,
    *,
    home_dir: Path | None = None,
    appdata_dir: Path | None = None,
    local_appdata_dir: Path | None = None,
) -> AppPaths:
    """Compute frozen persistence paths matching `shell/src/layout.rs`.

    Injectable directory overrides make tests deterministic across platforms.
    """
    if platform_kind is PlatformKind.MACOS:
        base_home = Path.home() if home_dir is None else home_dir
        base = base_home / "Library" / "Application Support" / APP_DIR_NAME
        return AppPaths(
            config_dir=base,
            data_dir=base,
            settings_file=base / "settings.json",
            eta_file=base / "eta-k.json",
            window_file=base / "window.json",
            update_state_file=base / "update-state.json",
            logs_dir=base / "logs",
            legacy_eta_file=base / "eta.json",
        )
    if platform_kind is PlatformKind.WINDOWS:
        fallback = Path(tempfile.gettempdir())
        roaming_root = (
            appdata_dir
            if appdata_dir is not None
            else Path(os.environ.get("APPDATA") or str(fallback))
        )
        local_root = (
            local_appdata_dir
            if local_appdata_dir is not None
            else Path(
                os.environ.get("LOCALAPPDATA")
                or os.environ.get("APPDATA")
                or str(fallback)
            )
        )
        roaming = roaming_root / APP_DIR_NAME
        local = local_root / APP_DIR_NAME
        return AppPaths(
            config_dir=roaming,
            data_dir=local,
            settings_file=roaming / "settings.json",
            eta_file=local / "eta-k.json",
            window_file=local / "window.json",
            update_state_file=local / "update-state.json",
            logs_dir=local / "logs",
            legacy_eta_file=roaming / "eta.json",
        )
    assert_never(platform_kind)


def create_slide_exporter(
    platform_kind: PlatformKind | None = None,
    *,
    batch: bool = False,
) -> SlideExporter:
    """Construct the concrete `SlideExporter` for `platform_kind`."""
    kind = detect_platform_kind() if platform_kind is None else platform_kind
    if kind is PlatformKind.MACOS:
        from report_to_wechat.adapters.ppt_mac_applescript import (
            MacAppleScriptSlideExporter,
        )

        mac_exporter = MacAppleScriptSlideExporter()
        if batch:
            mac_exporter.begin_batch_session()
        return mac_exporter
    if kind is PlatformKind.WINDOWS:
        from report_to_wechat.adapters.ppt_win_com import WinComSlideExporter

        win_exporter = WinComSlideExporter()
        if batch:
            win_exporter.begin_batch_session()
        return win_exporter
    assert_never(kind)


def create_word_host_factory(
    platform_kind: PlatformKind | None = None,
) -> WordHostFactory:
    """Return a `WordHostFactory` wiring the native desktop Word host for `platform_kind`."""
    kind = detect_platform_kind() if platform_kind is None else platform_kind
    if kind is PlatformKind.WINDOWS:

        def _build_win_host(
            image_ppi: int, marker_token: str, on_log: LogCallback
        ) -> WordDocumentHost:
            from report_to_wechat.adapters.word_win_com import WinComWordHost

            return WinComWordHost(
                image_ppi=image_ppi,
                marker_token=marker_token,
                on_log=on_log,
            )

        return _build_win_host
    if kind is PlatformKind.MACOS:

        def _build_mac_host(
            image_ppi: int, marker_token: str, on_log: LogCallback
        ) -> WordDocumentHost:
            from report_to_wechat.adapters.word_mac_applescript import (
                MacAppleScriptWordHost,
            )

            return MacAppleScriptWordHost(
                image_ppi=image_ppi,
                marker_token=marker_token,
                on_log=on_log,
            )

        return _build_mac_host
    assert_never(kind)


def _run_cleanup_safely(fn: Callable[[], None]) -> None:
    try:
        fn()
    except (OSError, RuntimeError, subprocess.SubprocessError):
        return


def _run_parallel_office_cleanups(
    ppt_cleanup: Callable[[], None],
    word_cleanup: Callable[[], None],
) -> None:
    ppt_thread = threading.Thread(
        target=_run_cleanup_safely, args=(ppt_cleanup,), daemon=True
    )
    word_thread = threading.Thread(
        target=_run_cleanup_safely, args=(word_cleanup,), daemon=True
    )
    ppt_thread.start()
    word_thread.start()
    ppt_thread.join()
    word_thread.join()


def create_platform_host(
    platform_kind: PlatformKind | None = None,
    *,
    paths: AppPaths | None = None,
    slide_exporter: SlideExporter | None = None,
    word_orphan_cleanup: Callable[[], None] | None = None,
) -> tuple[PlatformHost, Callable[[int], bool]]:
    """Construct `PlatformHost` and its process-liveness probe for `platform_kind`.

    On macOS, wires PowerPoint and Word orphan cleanups on independent threads
    so a stalled PowerPoint close never blocks Word recovery.
    """
    kind = detect_platform_kind() if platform_kind is None else platform_kind
    resolved_paths = resolve_app_paths(kind) if paths is None else paths
    if kind is PlatformKind.WINDOWS:
        from report_to_wechat.adapters.platform_windows import WindowsPlatformHost

        win_host = WindowsPlatformHost(paths=resolved_paths)
        return win_host, win_host.is_process_alive
    if kind is PlatformKind.MACOS:
        from report_to_wechat.adapters.platform_macos import (
            MacPlatformDeps,
            MacPlatformHost,
        )

        word_cleanup = (
            _cleanup_mac_word_orphans
            if word_orphan_cleanup is None
            else word_orphan_cleanup
        )

        def _cleanup_office_orphans() -> None:
            _run_parallel_office_cleanups(
                lambda: _cleanup_mac_ppt_orphans(slide_exporter),
                word_cleanup,
            )

        deps = MacPlatformDeps(on_worker_killed=_cleanup_office_orphans)
        mac_host = MacPlatformHost(paths=resolved_paths, deps=deps)
        return mac_host, mac_host.is_process_alive
    assert_never(kind)


def create_desktop_window(
    *, shell_mode: bool = False, no_browser: bool = False
) -> DesktopWindow | None:
    """Resolve the desktop surface (`ShellManagedWindow`, `BrowserDesktopWindow`, or None)."""
    from report_to_wechat.adapters.window_browser import (
        BrowserDesktopWindow,
        ShellManagedWindow,
    )

    if shell_mode:
        return ShellManagedWindow()
    if no_browser:
        return None
    return BrowserDesktopWindow()


def console_attacher(platform_kind: PlatformKind) -> Callable[[], object] | None:
    """Return the Windows parent-console attacher, or None on macOS."""
    if platform_kind is PlatformKind.WINDOWS:
        from report_to_wechat.adapters.platform_windows import attach_windows_console

        return attach_windows_console
    if platform_kind is PlatformKind.MACOS:
        return None
    assert_never(platform_kind)


_T = TypeVar("_T")


class _LazySlot(Generic[_T]):
    __slots__ = ("_lock", "_factory", "_loaded", "_value")

    def __init__(self, factory: Callable[[], _T]) -> None:
        self._lock = threading.Lock()
        self._factory = factory
        self._loaded = False
        self._value: _T | None = None

    def get(self) -> _T:
        if not self._loaded:
            with self._lock:
                if not self._loaded:
                    self._value = self._factory()
                    self._loaded = True
        if self._value is None:
            raise RuntimeError("Lazy adapter factory returned None.")
        return self._value


@dataclass(frozen=True, slots=True)
class _LazyAdapters:
    word_host_factory: _LazySlot[WordHostFactory] | None = None
    slide_exporter: _LazySlot[SlideExporter] | None = None
    font_resolver: _LazySlot[FontResolver] | None = None


@dataclass(frozen=True, slots=True)
class AdapterBundle:
    """Concrete adapter implementations supplied or lazily wired at composition time."""

    platform_host: PlatformHost | None = None
    desktop_window: DesktopWindow | None = None
    update_fetcher: UpdateFetcher | None = None
    word_orphan_cleanup: Callable[[], None] | None = None
    _word_host_factory: WordHostFactory | None = None
    _slide_exporter: SlideExporter | None = None
    _font_resolver: FontResolver | None = None
    _lazy: _LazyAdapters | None = None

    @property
    def word_host_factory(self) -> WordHostFactory | None:
        """Return explicit or lazily constructed `WordHostFactory`."""
        if self._word_host_factory is not None:
            return self._word_host_factory
        if self._lazy is not None and self._lazy.word_host_factory is not None:
            return self._lazy.word_host_factory.get()
        return None

    @property
    def slide_exporter(self) -> SlideExporter | None:
        """Return explicit or lazily constructed `SlideExporter`."""
        if self._slide_exporter is not None:
            return self._slide_exporter
        if self._lazy is not None and self._lazy.slide_exporter is not None:
            return self._lazy.slide_exporter.get()
        return None

    @property
    def font_resolver(self) -> FontResolver | None:
        """Return explicit or lazily constructed `FontResolver`."""
        if self._font_resolver is not None:
            return self._font_resolver
        if self._lazy is not None and self._lazy.font_resolver is not None:
            return self._lazy.font_resolver.get()
        return None


@dataclass(frozen=True, slots=True)
class AppContainer:
    """Resolved runtime dependencies wired once at application startup."""

    platform_kind: PlatformKind
    paths: AppPaths
    adapters: AdapterBundle


def _wire_default_adapters(
    platform_kind: PlatformKind,
    paths: AppPaths,
    *,
    shell_mode: bool,
) -> AdapterBundle:
    from report_to_wechat.adapters.github_release import GitHubReleaseFetcher

    # Defer heavy conversion adapters (Pillow/docx/lxml/pypdfium2) until accessed
    # so the HTTP workbench server process avoids ~140 unnecessary module imports.
    platform_host, _ = create_platform_host(platform_kind, paths=paths)
    desktop_window = create_desktop_window(shell_mode=shell_mode)
    lazy = _LazyAdapters(
        word_host_factory=_LazySlot(lambda: create_word_host_factory(platform_kind)),
        slide_exporter=_LazySlot(lambda: create_slide_exporter(platform_kind)),
        font_resolver=_LazySlot(lambda: _create_font_resolver(platform_kind)),
    )
    return AdapterBundle(
        platform_host=platform_host,
        desktop_window=desktop_window,
        update_fetcher=GitHubReleaseFetcher(),
        _lazy=lazy,
    )


def build_container(
    *,
    platform_kind: PlatformKind | None = None,
    paths: AppPaths | None = None,
    adapters: AdapterBundle | None = None,
    shell_mode: bool = False,
) -> AppContainer:
    """Construct the application container with concrete adapters wired for `platform_kind`."""
    resolved_platform = (
        detect_platform_kind() if platform_kind is None else platform_kind
    )
    resolved_paths = resolve_app_paths(resolved_platform) if paths is None else paths
    resolved_adapters = (
        _wire_default_adapters(resolved_platform, resolved_paths, shell_mode=shell_mode)
        if adapters is None
        else adapters
    )
    return AppContainer(
        platform_kind=resolved_platform,
        paths=resolved_paths,
        adapters=resolved_adapters,
    )


def select_eta_profile(platform_kind: PlatformKind) -> EtaProfile:
    """Return the platform-specific ETA workload and residual profile."""
    from report_to_wechat.domain.eta import MACOS_ETA_PROFILE, WINDOWS_ETA_PROFILE

    if platform_kind is PlatformKind.WINDOWS:
        return WINDOWS_ETA_PROFILE
    if platform_kind is PlatformKind.MACOS:
        return MACOS_ETA_PROFILE
    assert_never(platform_kind)


def create_workbench_services(
    container: AppContainer,
    *,
    engine_root: Path,
    shell_mode: bool = False,
    liveness: Callable[[int], bool] | None = None,
) -> tuple[Workbench, UpdaterService]:
    """Wire `Workbench` and `UpdaterService` from a constructed `AppContainer`."""
    from report_to_wechat.app.updater_service import UpdaterConfig, UpdaterService
    from report_to_wechat.app.workbench import Workbench, WorkbenchConfig

    host = container.adapters.platform_host
    fetcher = container.adapters.update_fetcher
    if host is None or fetcher is None:
        raise RuntimeError(
            "AppContainer must wire platform_host and update_fetcher before creating services."
        )
    resolved_liveness = (
        liveness
        if liveness is not None
        else (host.is_process_alive if isinstance(host, _LivenessHost) else None)
    )
    mac_word_cleanup = (
        container.adapters.word_orphan_cleanup or _cleanup_mac_word_orphans
        if host.platform_kind is PlatformKind.MACOS
        else None
    )
    workbench = Workbench(
        engine_root,
        host,
        config=WorkbenchConfig(
            shell_mode=shell_mode,
            eta_profile=select_eta_profile(host.platform_kind),
            is_process_alive=resolved_liveness,
            on_startup_cleanup=mac_word_cleanup,
            on_word_worker_failed=mac_word_cleanup,
        ),
    )
    paths = host.app_paths()
    updater = UpdaterService(
        fetcher,
        UpdaterConfig(
            platform_kind=host.platform_kind,
            state_file=paths.update_state_file,
            staging_dir=paths.data_dir / "updates",
        ),
        is_busy=workbench.is_busy,
    )
    return workbench, updater
