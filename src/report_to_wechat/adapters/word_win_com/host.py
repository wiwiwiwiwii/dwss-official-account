"""Windows Word COM implementation of `WordDocumentHost`."""

from __future__ import annotations

from collections.abc import Sequence
from pathlib import Path
from types import TracebackType

from report_to_wechat.adapters.word_win_com.doc_ops import (
    BodyExportOptions,
    export_body_html,
    export_docx_probe,
    locate_pages,
)
from report_to_wechat.adapters.word_win_com.protocols import ComDocument
from report_to_wechat.adapters.word_win_com.session import (
    ComRuntime,
    WordSession,
    close_document,
)
from report_to_wechat.app.ports import (
    FailedBlockLocator,
    LogCallback,
    WordHtmlExportResult,
    WordProbeResult,
)


def _noop_log(_message: str) -> None:
    return None


class WinComWordHost:
    """`WordDocumentHost` backed by Windows Word COM (`WordSession`)."""

    def __init__(
        self,
        *,
        image_ppi: int = 220,
        marker_token: str = "",
        on_log: LogCallback = _noop_log,
        com_runtime: ComRuntime | None = None,
    ) -> None:
        self._session = WordSession(
            image_ppi=image_ppi,
            marker_token=marker_token,
            on_log=on_log,
            com_runtime=com_runtime,
        )
        self._on_log = on_log
        self._shared_doc: ComDocument | None = None
        self._shared_doc_src: Path | None = None

    def __enter__(self) -> WinComWordHost:
        self._session.__enter__()
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        try:
            self._close_shared_doc()
        finally:
            self._session.__exit__(exc_type, exc, tb)

    def _close_shared_doc(self) -> None:
        if self._shared_doc is not None:
            close_document(self._shared_doc, on_log=self._on_log)
            self._shared_doc = None
            self._shared_doc_src = None

    def create_docx_probe(
        self,
        src: Path,
        dst: Path,
        *,
        toc_bookmarks: Sequence[str] = (),
    ) -> WordProbeResult:
        """Export `src` to a `.docx` probe with `_r2wx_page1` bookmark and optional TOC pages."""
        page1_count, toc_pages = export_docx_probe(
            self._session,
            src,
            dst,
            toc_bookmarks=toc_bookmarks,
            on_log=self._on_log,
        )
        return WordProbeResult(
            docx_path=dst,
            page1_para_count=page1_count,
            toc_pages=toc_pages,
        )

    def export_html(
        self,
        src: Path,
        dst: Path,
        *,
        image_ppi: int,
        toc_bookmarks: Sequence[str] = (),
        relinked: Path | None = None,
    ) -> WordHtmlExportResult:
        """Export `src` (or `relinked` copy) to filtered HTML and resolve `toc_bookmarks`."""
        self._session.image_ppi = image_ppi
        reused_doc: ComDocument | None = None
        if (
            relinked is None
            and self._shared_doc is not None
            and self._shared_doc_src == src
        ):
            reused_doc = self._shared_doc
            self._shared_doc = None
            self._shared_doc_src = None
        toc_pages = export_body_html(
            self._session,
            src,
            dst,
            BodyExportOptions(
                relinked=relinked,
                open_doc=reused_doc,
                toc_bookmarks=toc_bookmarks,
                on_log=self._on_log,
            ),
        )
        return WordHtmlExportResult(html_path=dst, toc_pages=toc_pages)

    def locate_failed_blocks(
        self,
        src: Path,
        locators: Sequence[FailedBlockLocator],
    ) -> dict[int, list[int]]:
        """Locate Word physical page numbers for failed blocks; degrades to `{}`."""
        return locate_pages(self._session, src, locators, on_log=self._on_log)
