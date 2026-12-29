"""Pure title assembly rules for Word and slide research reports."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
import re

DEFAULT_TITLE_PREFIX = "【东吴商社】"
DEFAULT_SUBTITLE_SEP = " | "
DEFAULT_TYPE_SEP = "："

_TICKER_CORE = r"(?:\d{4,6}(?:\.(?:SH|SZ|BJ|HK|SS))?|[A-Z]{1,5}(?:[.-][A-Z]{1,3})?)"
_BRACKETED_TICKER_RE = re.compile(r"\s*[（(]\s*" + _TICKER_CORE + r"\s*[）)]")
_EXCHANGE_SUFFIX_TICKER_RE = re.compile(r"\s+\d{4,6}\.(?:SH|SZ|BJ|HK|SS)\s*$")
# Bare 6-digit A-share tickers start with 0/3/6/8/9 so 4-digit years like 2025 stay intact.
_BARE_ASHARE_TICKER_RE = re.compile(r"\s+[03689]\d{5}\s*$")


@dataclass(frozen=True, slots=True)
class TitleFormatOptions:
    """User-configurable title assembly options."""

    prefix: str = DEFAULT_TITLE_PREFIX
    include_subtitle: bool = True
    subtitle_sep: str = DEFAULT_SUBTITLE_SEP
    include_type: bool = True
    type_sep: str = DEFAULT_TYPE_SEP


def strip_stock_ticker(company: str) -> str:
    """Remove bracketed, exchange-suffixed, or bare A-share stock tickers from a company name."""
    cleaned = _BRACKETED_TICKER_RE.sub("", company).strip()
    cleaned = _EXCHANGE_SUFFIX_TICKER_RE.sub("", cleaned).strip()
    return _BARE_ASHARE_TICKER_RE.sub("", cleaned).strip()


def _resolve_main_title(main_title: str, *, include_subtitle: bool) -> str | None:
    if not include_subtitle:
        return ""
    cleaned = strip_stock_ticker(main_title.strip())
    return cleaned or None


def _format_type_prefix(
    main_title: str,
    subtitle: str,
    report_type: str,
    opts: TitleFormatOptions,
) -> str:
    if not opts.include_type or not report_type:
        return ""
    if report_type in main_title or report_type in subtitle:
        return ""
    return f"{report_type}{opts.type_sep}"


def build_title(
    main_title: str,
    subtitle: str,
    report_type: str,
    *,
    options: TitleFormatOptions | None = None,
) -> str:
    """Assemble the final Official Account article title with exact legacy parity.

    - Missing ``subtitle`` returns an empty string.
    - When ``include_subtitle`` is True and ``main_title`` is empty (or empty after ticker
      removal), conservatively falls back to bare ``subtitle`` without prefix or type.
    - When ``include_subtitle`` is False, omits ``main_title`` while keeping prefix and type.
    - Deduplicates ``report_type`` by inspecting ``main_title`` and ``subtitle`` separately.
    """
    opts = options or TitleFormatOptions()
    cleaned_sub = subtitle.strip()
    if not cleaned_sub:
        return ""
    cleaned_main = _resolve_main_title(
        main_title, include_subtitle=opts.include_subtitle
    )
    if cleaned_main is None:
        return cleaned_sub
    type_text = _format_type_prefix(cleaned_main, cleaned_sub, report_type, opts)
    if cleaned_main:
        return f"{opts.prefix}{cleaned_main}{opts.subtitle_sep}{type_text}{cleaned_sub}"
    return f"{opts.prefix}{type_text}{cleaned_sub}"


def extract_header_company(headers: Sequence[str]) -> str:
    """Extract fallback company name preceding ``证券研究报告`` from Word header strings."""
    for text in headers:
        cleaned = re.sub(r"\s+", " ", text).strip()
        lead = cleaned.split("证券研究报告")[0].strip()
        if lead and lead != cleaned:
            return lead
    return ""
