"""macOS platform adapter implementing `PlatformHost`.

Detects Word and PowerPoint via standard `/Applications` paths then Spotlight
`mdfind`, terminates worker process trees via `pkill` + `SIGKILL`, and invokes
an optional injected `on_worker_killed` callback without importing
`ppt_mac_applescript` (breaking the v3 circular dep).
"""

from __future__ import annotations

import os
import plistlib
import signal
import subprocess
import threading
import time
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path
from xml.parsers.expat import ExpatError

from report_to_wechat.app.ports import (
    AppPaths,
    CancelPredicate,
    DependencyRow,
    PlatformKind,
)

APP_DIR_NAME = "报告转公众号"
WORD_BUNDLE_ID = "com.microsoft.Word"
WORD_APP_NAME = "Microsoft Word.app"
POWERPOINT_BUNDLE_ID = "com.microsoft.Powerpoint"
POWERPOINT_APP_NAME = "Microsoft PowerPoint.app"
MDFIND_TIMEOUT_S = 3.0
PKILL_TIMEOUT_S = 10.0
DEFAULT_CLEANUP_DELAY_S = 2.0


@dataclass(frozen=True, slots=True)
class CommandOutput:
    """Minimal captured subprocess output for injectable macOS shell calls."""

    returncode: int
    stdout: str


CommandRunner = Callable[[Sequence[str], float], CommandOutput]
SignalSender = Callable[[int, int], None]
FileCheck = Callable[[Path], bool]


def _default_run_command(args: Sequence[str], timeout_s: float) -> CommandOutput:
    completed = subprocess.run(
        list(args),
        capture_output=True,
        text=True,
        check=False,
        timeout=timeout_s,
    )
    return CommandOutput(returncode=completed.returncode, stdout=completed.stdout)


def _default_is_file(path: Path) -> bool:
    return path.is_file()


def _sigkill_number() -> int:
    value: object = getattr(signal, "SIGKILL", signal.SIGTERM)
    return value if isinstance(value, int) else int(signal.SIGTERM)


def default_macos_app_paths(home_dir: Path | None = None) -> AppPaths:
    """Resolve macOS `AppPaths` under `~/Library/Application Support/报告转公众号`."""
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


@dataclass(frozen=True, slots=True)
class MacPlatformDeps:
    """Injectable system collaborators for deterministic cross-platform tests."""

    app_dirs: tuple[Path, ...] = (Path("/Applications"), Path.home() / "Applications")
    run_command: CommandRunner = _default_run_command
    send_signal: SignalSender = os.kill
    is_file: FileCheck = _default_is_file
    sleep_fn: Callable[[float], None] = time.sleep
    cleanup_delay_s: float = DEFAULT_CLEANUP_DELAY_S
    on_worker_killed: Callable[[], None] | None = None


class MacPlatformHost:
    """macOS implementation of `PlatformHost`."""

    def __init__(
        self,
        *,
        paths: AppPaths | None = None,
        deps: MacPlatformDeps | None = None,
    ) -> None:
        self._paths = default_macos_app_paths() if paths is None else paths
        self._deps = MacPlatformDeps() if deps is None else deps
        self._lock = threading.Lock()
        self._cleanup_threads: list[threading.Thread] = []

    @property
    def platform_kind(self) -> PlatformKind:
        """Target platform identifier (`macos-arm64`)."""
        return PlatformKind.MACOS

    @property
    def word_installed(self) -> bool:
        """Return True when `Microsoft Word.app` is installed on this Mac."""
        return self.find_word_app() is not None

    def app_paths(self) -> AppPaths:
        """Return resolved macOS application persistence paths."""
        return self._paths

    def find_word_app(self) -> Path | None:
        """Locate `Microsoft Word.app` in standard app folders or via Spotlight."""
        return self._find_office_app(WORD_APP_NAME, WORD_BUNDLE_ID)

    def find_powerpoint_app(self) -> Path | None:
        """Locate `Microsoft PowerPoint.app` in standard app folders or via Spotlight."""
        return self._find_office_app(POWERPOINT_APP_NAME, POWERPOINT_BUNDLE_ID)

    def _find_in_app_dirs(self, app_name: str) -> Path | None:
        for folder in self._deps.app_dirs:
            candidate = folder / app_name
            if self._deps.is_file(candidate / "Contents" / "Info.plist"):
                return candidate
        return None

    def _find_office_app(self, app_name: str, bundle_id: str) -> Path | None:
        found = self._find_in_app_dirs(app_name)
        if found is not None:
            return found
        return self._find_bundle_via_spotlight(bundle_id)

    def _query_spotlight_apps(self, query: str) -> list[Path]:
        try:
            output = self._deps.run_command(["mdfind", query], MDFIND_TIMEOUT_S)
        except (OSError, TimeoutError, subprocess.SubprocessError):
            return []
        apps: list[Path] = []
        for line in output.stdout.splitlines():
            trimmed = line.strip()
            if not trimmed:
                continue
            candidate = Path(trimmed)
            if candidate.suffix == ".app" and self._deps.is_file(
                candidate / "Contents" / "Info.plist"
            ):
                apps.append(candidate)
        return apps

    def _find_bundle_via_spotlight(self, bundle_id: str) -> Path | None:
        query = f"kMDItemCFBundleIdentifier == '{bundle_id}'"
        apps = self._query_spotlight_apps(query)
        return apps[0] if apps else None

    def _bundle_id_of_app(self, app_path: Path) -> str | None:
        plist_path = app_path / "Contents" / "Info.plist"
        try:
            parsed: object = plistlib.loads(plist_path.read_bytes())
        except (OSError, plistlib.InvalidFileException, ExpatError, ValueError):
            lower = app_path.name.lower()
            if "word" in lower:
                return WORD_BUNDLE_ID
            if "powerpoint" in lower:
                return POWERPOINT_BUNDLE_ID
            return None
        if isinstance(parsed, dict):
            raw = parsed.get("CFBundleIdentifier")
            if isinstance(raw, str):
                return raw
        return None

    def _probe_both_via_spotlight(self) -> tuple[bool, bool]:
        query = (
            f"kMDItemCFBundleIdentifier == '{WORD_BUNDLE_ID}' || "
            f"kMDItemCFBundleIdentifier == '{POWERPOINT_BUNDLE_ID}'"
        )
        word_found = False
        ppt_found = False
        for candidate in self._query_spotlight_apps(query):
            bid = self._bundle_id_of_app(candidate)
            if bid == WORD_BUNDLE_ID:
                word_found = True
            elif bid == POWERPOINT_BUNDLE_ID:
                ppt_found = True
        return word_found, ppt_found

    def _probe_office_apps(self) -> tuple[bool, bool]:
        word_ok = self._find_in_app_dirs(WORD_APP_NAME) is not None
        ppt_ok = self._find_in_app_dirs(POWERPOINT_APP_NAME) is not None
        if word_ok and ppt_ok:
            return True, True
        if not word_ok and not ppt_ok:
            return self._probe_both_via_spotlight()
        if not word_ok:
            word_ok = self._find_bundle_via_spotlight(WORD_BUNDLE_ID) is not None
        if not ppt_ok:
            ppt_ok = self._find_bundle_via_spotlight(POWERPOINT_BUNDLE_ID) is not None
        return word_ok, ppt_ok

    def office_dependency_rows(self) -> list[DependencyRow]:
        """Return Office dependency rows probing both Word and PowerPoint apps."""
        word_ok, powerpoint_ok = self._probe_office_apps()
        return [
            DependencyRow(
                name="Microsoft Word 桌面版",
                ok=word_ok,
                detail=(
                    "已安装，转换时验证可用性"
                    if word_ok
                    else "正文、周报、.doc 与文末三表需要；标准 .docx 点评无需 Word"
                ),
                installable=False,
                optional=True,
                needed_for="word",
            ),
            DependencyRow(
                name="Microsoft PowerPoint 桌面版",
                ok=powerpoint_ok,
                detail=(
                    "已安装，转换时验证可用性"
                    if powerpoint_ok
                    else "仅 .ppt/.pptx 需要；PDF 不受影响"
                ),
                installable=False,
                optional=True,
                needed_for="ppt",
            ),
        ]

    def is_process_alive(self, pid: int) -> bool:
        """Check process liveness via `os.kill(pid, 0)`."""
        if pid <= 0:
            return False
        try:
            self._deps.send_signal(pid, 0)
            return True
        except ProcessLookupError:
            return False
        except PermissionError:
            return True
        except OSError:
            return False

    def kill_process_tree(self, pid: int) -> None:
        """Terminate child processes with `pkill -KILL -P`, then kill parent, then schedule cleanup."""
        try:
            self._deps.run_command(["pkill", "-KILL", "-P", str(pid)], PKILL_TIMEOUT_S)
        except (OSError, TimeoutError, subprocess.SubprocessError):
            pass_handled = True
            _ = pass_handled
        try:
            self._deps.send_signal(pid, _sigkill_number())
        except OSError:
            pass_handled = True
            _ = pass_handled
        if self._deps.on_worker_killed is not None:
            thread = threading.Thread(
                target=self._run_post_kill_cleanup,
                args=(self._deps.on_worker_killed,),
                daemon=True,
            )
            with self._lock:
                self._cleanup_threads = [
                    t for t in self._cleanup_threads if t.is_alive()
                ] + [thread]
            thread.start()

    def wait_pending_cleanup(self, timeout_s: float = 15.0) -> None:
        """Join all pending post-kill Office cleanup threads within `timeout_s`."""
        deadline = time.monotonic() + max(0.0, timeout_s)
        with self._lock:
            threads = list(self._cleanup_threads)
        for thread in threads:
            thread.join(timeout=max(0.0, deadline - time.monotonic()))
        with self._lock:
            self._cleanup_threads = [t for t in self._cleanup_threads if t.is_alive()]

    def _run_post_kill_cleanup(self, callback: Callable[[], None]) -> None:
        self._deps.sleep_fn(self._deps.cleanup_delay_s)
        try:
            callback()
        except (OSError, RuntimeError, subprocess.SubprocessError):
            return

    def reap_word_instance(self, marker_token: str) -> None:
        """No-op on macOS; shared Word never gets force-killed (cleanup runs via `on_worker_killed`)."""
        _ = marker_token

    def wait_powerpoint_exit(self, pid: int, is_cancelled: CancelPredicate) -> bool:
        """No-op on macOS; PowerPoint lifecycle is coordinated by AppleScript cleanup."""
        _ = (pid, is_cancelled)
        return True

    def kill_powerpoint_process(self, pid: int) -> None:
        """No-op on macOS; never force-kill the user's shared PowerPoint app."""
        _ = pid

    def accessible_path(self, path: Path) -> Path:
        """Return absolute path on macOS."""
        return path.absolute()

    def collect_diagnostic_env_lines(self) -> list[str]:
        """macOS emits no Windows-specific registry/security-tool lines."""
        return []

    def show_alert(self, title: str, message: str) -> None:
        """No-op interactive alert on macOS (UI surfaces notices in-page)."""
        _ = (title, message)
