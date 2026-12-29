"""Pure page-1 title extraction and colon splitting for PDF/PPT slide decks."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
import math
import re

TITLE_LINE_RATIO = 0.9
TITLE_SPLIT_MAX = 24

_COLON_RE = re.compile(r"[：:]")
_COMPANY_KIND_SUFFIX_RE = re.compile(r"\s*(?:深度报告|深度|点评|周报)$")
_LATIN_START_RE = re.compile(r"[A-Za-z0-9]")
_LATIN_END_RE = re.compile(r"[A-Za-z0-9,.;:!?)]$")


@dataclass(frozen=True, slots=True)
class StyledLine:
    """A single reading-order line extracted from slide page 1 with median font size."""

    text: str
    font_size: float


@dataclass(frozen=True, slots=True)
class SlideTitleInfo:
    """Structured title and inferred report kind extracted from slide page 1."""

    raw_title: str
    main_title: str
    subtitle: str
    report_kind: str


def join_title_lines(parts: Sequence[str]) -> str:
    """Join multi-line cover titles, inserting a space only between Latin/digit boundaries."""
    text = ""
    for part in parts:
        normalized = re.sub(r"\s+", " ", part).strip()
        if (
            text
            and _LATIN_START_RE.match(normalized) is not None
            and _LATIN_END_RE.search(text) is not None
        ):
            text += " "
        text += normalized
    return text


def select_title_from_lines(
    lines: Sequence[StyledLine],
    *,
    line_ratio: float = TITLE_LINE_RATIO,
) -> str:
    """Select the tallest line on page 1 plus contiguous lines at >= ``line_ratio`` of its size."""
    if not lines:
        return ""
    tallest = max(line.font_size for line in lines)
    start = next(index for index, line in enumerate(lines) if line.font_size == tallest)
    end = start
    threshold = tallest * line_ratio
    min_size = threshold - math.ulp(threshold)
    while start > 0 and lines[start - 1].font_size >= min_size:
        start -= 1
    while end + 1 < len(lines) and lines[end + 1].font_size >= min_size:
        end += 1
    return join_title_lines([line.text for line in lines[start : end + 1]])


def split_colon_title(
    title: str,
    *,
    max_prefix_len: int = TITLE_SPLIT_MAX,
) -> tuple[str, str]:
    """Split ``公司名：报告标题`` into ``(company, report_title)`` with trailing kind cleanup.

    Returns ``("", title.strip())`` when no valid colon split is present.
    """
    match = _COLON_RE.search(title)
    if match is None or not (0 < match.start() <= max_prefix_len):
        return ("", title.strip())
    rest = title[match.end() :].strip()
    if not rest:
        return ("", title.strip())
    company = title[: match.start()].strip()
    stripped = _COMPANY_KIND_SUFFIX_RE.sub("", company)
    return (stripped or company, rest)


def infer_slide_report_kind(lines: Sequence[StyledLine], title: str) -> str:
    """Infer ``周报`` / ``点评`` / ``深度`` from cover lines and extracted title."""
    compact = re.sub(r"\s+", "", "".join(line.text for line in lines))
    if title.rstrip().endswith("周报") or "周报" in compact:
        return "周报"
    if "点评" in compact:
        return "点评"
    return "深度"


def extract_slide_title(lines: Sequence[StyledLine]) -> SlideTitleInfo:
    """Extract raw title, split company/title fields, and report kind from page-1 lines."""
    raw_title = select_title_from_lines(lines)
    main_title, subtitle = split_colon_title(raw_title)
    report_kind = infer_slide_report_kind(lines, raw_title)
    return SlideTitleInfo(
        raw_title=raw_title,
        main_title=main_title,
        subtitle=subtitle,
        report_kind=report_kind,
    )
