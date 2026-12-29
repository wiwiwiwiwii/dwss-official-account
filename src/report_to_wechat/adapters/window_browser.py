"""Desktop window adapters for system browser launch and shell-managed mode."""

from __future__ import annotations

import webbrowser
from collections.abc import Callable

UrlOpener = Callable[[str], bool]


class BrowserDesktopWindow:
    """`DesktopWindow` adapter opening the workbench in the system default browser."""

    def __init__(self, *, opener: UrlOpener | None = None) -> None:
        self._opener: UrlOpener = webbrowser.open_new if opener is None else opener

    def open_url(self, url: str) -> None:
        """Open `url` in a new browser window or tab; raise RuntimeError on launch failure."""
        if not self._opener(url):
            raise RuntimeError(
                "无法自动打开系统默认浏览器，请检查默认浏览器设置后重试。"
            )

    def is_shell_managed(self) -> bool:
        """Return False because lifecycle is managed by browser heartbeats."""
        return False


class ShellManagedWindow:
    """`DesktopWindow` adapter used when supervised by the Rust Tauri 2 desktop shell."""

    def open_url(self, url: str) -> None:
        """No-op because the Tauri shell reads `--ready-file` and navigates its WebView."""
        _ = url

    def is_shell_managed(self) -> bool:
        """Return True because lifecycle is supervised via `--shell-mode` stdin EOF."""
        return True
