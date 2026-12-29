"""Public interface for OOXML ZIP guards, .docx/.pptx/.ppt inspection, and chart relinking."""

from __future__ import annotations

from report_to_wechat.adapters.ooxml.chart_relink import (
    CHART_CONTENT_TYPE,
    CHART_NS,
    CT_NS,
    HYPERLINK_TYPE,
    OLE_LINK_TYPE,
    PKG_REL_NS,
    REL_NS,
    W_NS,
    ChartRelinkEntry,
    RelinkResult,
    relink_local_charts,
)
from report_to_wechat.adapters.ooxml.docx_captions import (
    WORD_NS,
    docx_body_paragraphs,
    docx_caption_numbers,
)
from report_to_wechat.adapters.ooxml.docx_package import (
    DocxPackage,
    open_docx_package,
)
from report_to_wechat.adapters.ooxml.docx_inspector import (
    ETA_SUMMARY_CONTROLS,
    TITLE_TAGS,
    classify_docx_kind,
    detect_kind_from_docx,
    docx_parts,
    docx_stats,
    extract_docx_heading_outline,
    extract_docx_heading_text_occurrences,
    header_company,
)
from report_to_wechat.adapters.ooxml.docx_summary import (
    SummaryExtractResult,
    SummaryExtractStatus,
    extract_docx_summary,
)
from report_to_wechat.adapters.ooxml.docx_titles import read_docx_title_fields
from report_to_wechat.adapters.ooxml.docx_toc import (
    TocAnchorEntry,
    has_docx_body_headings_in_tables,
    read_docx_toc_anchors,
    select_docx_toc_anchors,
)
from report_to_wechat.adapters.ooxml.pptx_inspector import (
    is_ppt_encrypted,
    is_pptx_zip_package,
    pptx_slide_counts,
)
from report_to_wechat.adapters.ooxml.zip_guard import (
    CENTRAL_HEADER_SIZE,
    MAX_PART_BYTES,
    MAX_ZIP_ENTRIES,
    MAX_ZIP_RECORD_BOUND,
    ZipGuardError,
    open_bounded_zip,
    read_bounded_info,
    read_bounded_member,
    zip_entry_count,
)

__all__ = [
    "CENTRAL_HEADER_SIZE",
    "CHART_CONTENT_TYPE",
    "CHART_NS",
    "CT_NS",
    "ETA_SUMMARY_CONTROLS",
    "HYPERLINK_TYPE",
    "MAX_PART_BYTES",
    "MAX_ZIP_ENTRIES",
    "MAX_ZIP_RECORD_BOUND",
    "OLE_LINK_TYPE",
    "PKG_REL_NS",
    "REL_NS",
    "TITLE_TAGS",
    "WORD_NS",
    "W_NS",
    "ChartRelinkEntry",
    "DocxPackage",
    "RelinkResult",
    "SummaryExtractResult",
    "SummaryExtractStatus",
    "TocAnchorEntry",
    "ZipGuardError",
    "classify_docx_kind",
    "detect_kind_from_docx",
    "docx_body_paragraphs",
    "docx_caption_numbers",
    "docx_parts",
    "docx_stats",
    "extract_docx_heading_outline",
    "extract_docx_heading_text_occurrences",
    "extract_docx_summary",
    "has_docx_body_headings_in_tables",
    "header_company",
    "is_ppt_encrypted",
    "is_pptx_zip_package",
    "open_bounded_zip",
    "open_docx_package",
    "pptx_slide_counts",
    "read_bounded_info",
    "read_bounded_member",
    "read_docx_title_fields",
    "read_docx_toc_anchors",
    "relink_local_charts",
    "select_docx_toc_anchors",
    "zip_entry_count",
]
