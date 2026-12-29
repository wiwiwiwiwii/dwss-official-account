"""Caption/source regex patterns, text normalization, and loose-key matching."""

from __future__ import annotations

import re

CAPTION_RE = re.compile(r"^\s*(图|表)\s*(\d+)\s*[：:]")
LEVEL_CAPTION_RE = re.compile(r"^\s*(图|表)\s*%\d\s*[：:]")
SOURCE_RE = re.compile(r"^\s*(?:数据来源|资料来源|资料及数据来源|[Ss]ources?)\s*[：:]")
SOURCE_LINE_RE = re.compile(
    r"^\s*(?:数据来源|资料来源|资料及数据来源|[Ss]ources?|注\s*\d*|单位)\s*[：:]"
)
TOC_ENTRY_RE = re.compile(r"\.{3,}\s*\d+\s*$")
FIGURE_TOC_CAPTION_RE = re.compile(
    r"^\s*(?:图表|图|表|figure|fig|table|exhibit|chart)\s*\d",
    re.IGNORECASE,
)

_LOOSE_KEY_STRIP_RE = re.compile(r"[^0-9A-Za-z\u4e00-\u9fff]+")
_LOOSE_TEXT_PUNCT_RE = re.compile(
    r"[()（）\[\]【】{}<>《》:：;；,，.。!！?？、\"'‘’“”\-—–_/\\]+"
)


def normalize_text(text: str) -> str:
    """Replace NBSP with spaces, collapse runs of whitespace, and strip ends."""
    cleaned = text.replace("\xa0", " ")
    return re.sub(r"\s+", " ", cleaned).strip()


def loose_key(text: str) -> str:
    """Reduce text to lowercase ASCII alphanumerics and CJK ideographs for body self-checks."""
    return _LOOSE_KEY_STRIP_RE.sub("", text).lower()


def loose_text_key(text: str) -> str:
    """Normalize text by lowercasing and removing spaces and common punctuation."""
    cleaned = normalize_text(text).lower()
    cleaned = re.sub(r"[\s\u3000]+", "", cleaned)
    return _LOOSE_TEXT_PUNCT_RE.sub("", cleaned)


def _either_startswith(left: str, right: str) -> bool:
    return left.startswith(right) or right.startswith(left)


def _either_contains(left: str, right: str) -> bool:
    return left in right or right in left


def heading_text_match_score(block_text: str, outline_text: str) -> int:
    """Score similarity between an HTML block heading and a DOCX outline heading (0..100)."""
    bt = normalize_text(block_text)
    ot = normalize_text(outline_text)
    if not bt or not ot:
        return 0
    if bt == ot:
        return 100
    bkey = loose_text_key(bt)
    okey = loose_text_key(ot)
    if not bkey or not okey:
        return 0
    tiers = (
        (bkey == okey, 95),
        (_either_startswith(bt, ot), 85),
        (_either_startswith(bkey, okey), 80),
        (_either_contains(bt, ot), 70),
        (_either_contains(bkey, okey), 65),
    )
    return next((score for matched, score in tiers if matched), 0)


def is_caption_text(text: str) -> bool:
    """Return True if ``text`` starts with a figure/table caption like ``图1：`` or ``表2:``."""
    return CAPTION_RE.match(text) is not None


def parse_caption_number(text: str) -> tuple[str, int] | None:
    """Parse leading ``(kind, number)`` from a figure/table caption, or ``None``."""
    match = CAPTION_RE.match(text)
    if match is None:
        return None
    return (match.group(1), int(match.group(2)))


def is_source_text(text: str) -> bool:
    """Return True if ``text`` starts with a figure/table source attribution prefix."""
    return SOURCE_RE.match(text) is not None


def is_source_or_note_line(text: str) -> bool:
    """Return True if ``text`` starts with a source, footnote (``注``), or unit (``单位``) prefix."""
    return SOURCE_LINE_RE.match(text) is not None
