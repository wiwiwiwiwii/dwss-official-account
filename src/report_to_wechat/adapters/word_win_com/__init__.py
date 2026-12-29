"""Public interface for the Windows Word COM automation adapter."""

from __future__ import annotations

from report_to_wechat.adapters.word_win_com.doc_ops import (
    BodyExportOptions,
    com_has_body_headings,
    com_header_texts,
    com_title_texts,
    detect_doc_kind_via_com,
    detect_doc_kind_with_probe,
    export_body_html,
    locate_pages,
    recheck_doc_table_headings,
)
from report_to_wechat.adapters.word_win_com.host import WinComWordHost
from report_to_wechat.adapters.word_win_com.protocols import (
    TITLE_TAGS,
    WD_DO_NOT_SAVE_CHANGES,
    WD_FORMAT_FILTERED_HTML,
    WD_FORMAT_XML_DOCUMENT,
    WD_GO_TO_ABSOLUTE,
    WD_GO_TO_PAGE,
    ComDocument,
    ComParagraph,
    ComRange,
    ComWordApplication,
    iter_com_collection,
)
from report_to_wechat.adapters.word_win_com.session import (
    ComRuntime,
    WordSession,
    close_document,
    end_marked_word,
    is_word_com_available,
    window_title_matches_caption,
)

__all__ = [
    "TITLE_TAGS",
    "WD_DO_NOT_SAVE_CHANGES",
    "WD_FORMAT_FILTERED_HTML",
    "WD_FORMAT_XML_DOCUMENT",
    "WD_GO_TO_ABSOLUTE",
    "WD_GO_TO_PAGE",
    "BodyExportOptions",
    "ComDocument",
    "ComParagraph",
    "ComRange",
    "ComRuntime",
    "ComWordApplication",
    "WinComWordHost",
    "WordSession",
    "close_document",
    "com_has_body_headings",
    "com_header_texts",
    "com_title_texts",
    "detect_doc_kind_via_com",
    "detect_doc_kind_with_probe",
    "end_marked_word",
    "export_body_html",
    "is_word_com_available",
    "iter_com_collection",
    "locate_pages",
    "recheck_doc_table_headings",
    "window_title_matches_caption",
]
