"""Public interface for report title assembly and slide page-1 title extraction."""

from __future__ import annotations

from report_to_wechat.domain.titles.assembly import (
    DEFAULT_SUBTITLE_SEP,
    DEFAULT_TITLE_PREFIX,
    DEFAULT_TYPE_SEP,
    TitleFormatOptions,
    build_title,
    extract_header_company,
    strip_stock_ticker,
)
from report_to_wechat.domain.titles.slides import (
    TITLE_LINE_RATIO,
    TITLE_SPLIT_MAX,
    SlideTitleInfo,
    StyledLine,
    extract_slide_title,
    infer_slide_report_kind,
    join_title_lines,
    select_title_from_lines,
    split_colon_title,
)

__all__ = [
    "DEFAULT_SUBTITLE_SEP",
    "DEFAULT_TITLE_PREFIX",
    "DEFAULT_TYPE_SEP",
    "TITLE_LINE_RATIO",
    "TITLE_SPLIT_MAX",
    "SlideTitleInfo",
    "StyledLine",
    "TitleFormatOptions",
    "build_title",
    "extract_header_company",
    "extract_slide_title",
    "infer_slide_report_kind",
    "join_title_lines",
    "select_title_from_lines",
    "split_colon_title",
    "strip_stock_ticker",
]
