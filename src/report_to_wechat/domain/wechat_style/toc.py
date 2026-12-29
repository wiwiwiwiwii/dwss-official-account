"""Pure TOC line parsing, content-TOC selection, and TOC block filtering rules."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
import re

from report_to_wechat.domain.wechat_style.text_rules import (
    FIGURE_TOC_CAPTION_RE,
    TOC_ENTRY_RE,
    loose_text_key,
    normalize_text,
)

TOC_HEADING_TITLES: frozenset[str] = frozenset(
    {"目录", "内容目录", "图表目录", "Contents", "Table of Contents"}
)
TOC_COMPACT_TITLES: frozenset[str] = frozenset({"目录", "内容目录", "图表目录"})
_TEMPLATE_TOC_KEYS = frozenset(
    loose_text_key(title)
    for title in (
        "一级标题（楷体_GB2312四号加粗）",
        "二级标题（楷体_GB2312小四加粗）",
        "三级标题（楷体_GB2312五号加粗）",
    )
)

_TOC_NUMBER_PREFIX_RE = re.compile(
    r"^\s*(?:\d+(?:[.．]\d+)*(?:[.．]|\s+)|[一二三四五六七八九十]+[、.]\s*)"
)
_TOC_CONTROL_CHARS = ("\r", "\x07", "\x13", "\x14", "\x15", "\x1e")
_TOC_TAB_PAGE_RE = re.compile(r"^[0-9]{1,4}$")
_TOC_TRAILING_PAGE_RE = re.compile(r"[.…\s\t]{2,}([0-9]{1,4})\s*$")
_TOC_TRAILING_DOTS_RE = re.compile(r"[.…]{2,}\s*$")
_TOC_STYLE_LEVEL_RE = re.compile(r"([0-9]+)\s*$")
_TOC_ATTR_TOKEN_RE = re.compile(
    r"(?:^|[^a-z0-9])(?:mso[_-]?)?toc(?:heading|[0-9]+)?(?=$|[^a-z])",
    re.IGNORECASE,
)


@dataclass(frozen=True, slots=True)
class TocEntry:
    """A single parsed table-of-contents entry."""

    level: int
    title: str
    page: int | None = None


@dataclass(frozen=True, slots=True)
class OutlineHeading:
    """A document outline heading extracted from Word heading styles."""

    level: int
    text: str


def looks_like_figure_caption(title: str) -> bool:
    """Return True when a TOC entry looks like a list-of-figures/tables item."""
    return FIGURE_TOC_CAPTION_RE.match(title) is not None


def toc_title_key(title: str) -> str:
    """Strip leading chapter numbering (``1.`` / ``1.1 `` / ``一、``) before loose matching.

    Requires a dot or whitespace after digits so year/quarter titles like ``2025年市场回顾``
    or ``3Q收入`` keep their leading numbers intact.
    """
    stripped = _TOC_NUMBER_PREFIX_RE.sub("", title)
    return loose_text_key(stripped)


def parse_toc_style_level(style_name: str) -> int:
    """Infer TOC indentation level (1..9) from trailing digits in a style name, defaulting to 1."""
    match = _TOC_STYLE_LEVEL_RE.search(style_name)
    if match is None:
        return 1
    return max(1, min(9, int(match.group(1))))


def _split_toc_page_number(raw: str) -> tuple[str, int | None]:
    if "\t" in raw:
        parts = raw.split("\t")
        last = parts[-1].strip()
        if _TOC_TAB_PAGE_RE.fullmatch(last) is not None:
            return ("\t".join(parts[:-1]), int(last))
    match = _TOC_TRAILING_PAGE_RE.search(raw)
    if match is not None:
        return (raw[: match.start()], int(match.group(1)))
    return (raw, None)


def parse_toc_line(raw: str, *, level: int = 1) -> TocEntry | None:
    """Parse one raw TOC field paragraph line into a ``TocEntry``, or ``None`` if ignored."""
    cleaned = raw
    for ch in _TOC_CONTROL_CHARS:
        cleaned = cleaned.replace(ch, "")
    cleaned = cleaned.replace("\x0b", " ").replace("\xa0", " ")
    if not cleaned.strip():
        return None
    title, page = _split_toc_page_number(cleaned)
    title = _TOC_TRAILING_DOTS_RE.sub("", title.replace("\t", " "))
    title = normalize_text(title)
    if not title or title in TOC_HEADING_TITLES:
        return None
    return TocEntry(level=max(1, level), title=title, page=page)


def _score_toc_candidate(entries: Sequence[TocEntry], outline_keys: set[str]) -> int:
    score = 0
    for entry in entries:
        key = toc_title_key(entry.title)
        if key and key in outline_keys:
            score += 2
        if looks_like_figure_caption(entry.title):
            score -= 2
    return score


def _is_stale_template_toc(entries: Sequence[TocEntry], outline_keys: set[str]) -> bool:
    keys = {toc_title_key(entry.title) for entry in entries}
    return (
        bool(outline_keys)
        and keys <= _TEMPLATE_TOC_KEYS
        and keys.isdisjoint(outline_keys)
    )


def select_content_toc(
    toc_lists: Sequence[Sequence[TocEntry]],
    outline: Sequence[OutlineHeading],
) -> tuple[TocEntry, ...]:
    """Choose the main content TOC, rejecting template examples unrelated to the outline."""
    outline_keys = {toc_title_key(item.text) for item in outline if item.text}
    outline_keys.discard("")
    candidates = (
        tuple(toc)
        for toc in toc_lists
        if toc and not _is_stale_template_toc(toc, outline_keys)
    )
    return max(
        candidates, key=lambda toc: _score_toc_candidate(toc, outline_keys), default=()
    )


def _numbered_toc_key(title: str) -> str:
    match = _TOC_NUMBER_PREFIX_RE.match(title)
    if match is None:
        return ""
    prefix = match.group(0)
    digits = re.findall(r"[0-9]+", prefix)
    prefix_key = ".".join(digits) if digits else loose_text_key(prefix)
    stripped = toc_title_key(title)
    return f"{prefix_key}|{stripped}" if stripped else ""


def _record_unique_level(
    mapping: dict[str, int | None],
    key: str,
    level: int,
) -> None:
    if not key:
        return
    if key not in mapping:
        mapping[key] = level
    elif mapping[key] != level:
        mapping[key] = None


def _build_outline_level_maps(
    outline: Sequence[OutlineHeading],
) -> tuple[dict[str, int | None], dict[str, int | None]]:
    exact_map: dict[str, int | None] = {}
    stripped_map: dict[str, int | None] = {}
    for item in outline:
        level = max(1, item.level)
        _record_unique_level(exact_map, _numbered_toc_key(item.text), level)
        _record_unique_level(stripped_map, toc_title_key(item.text), level)
    return exact_map, stripped_map


def _resolve_outline_level(
    title: str,
    fallback_level: int,
    exact_map: dict[str, int | None],
    stripped_map: dict[str, int | None],
) -> int:
    exact_key = _numbered_toc_key(title)
    if exact_key:
        exact_level = exact_map.get(exact_key)
        if exact_level is not None:
            return exact_level
    stripped_level = stripped_map.get(toc_title_key(title))
    if stripped_level is not None:
        return stripped_level
    return fallback_level


def _normalize_selected_toc(
    selected: Sequence[TocEntry],
    outline: Sequence[OutlineHeading],
) -> list[TocEntry]:
    exact_levels, stripped_levels = _build_outline_level_maps(outline)
    normalized: list[TocEntry] = []
    for entry in selected:
        title = entry.title.strip()
        if not title or looks_like_figure_caption(title):
            continue
        level = _resolve_outline_level(
            title, max(1, entry.level), exact_levels, stripped_levels
        )
        normalized.append(TocEntry(level=level, title=title, page=entry.page))
    return normalized


def _outline_to_toc_entries(outline: Sequence[OutlineHeading]) -> list[TocEntry]:
    return [
        TocEntry(level=max(1, item.level), title=item.text.strip(), page=None)
        for item in outline
        if item.text.strip()
    ]


def filter_toc_entries(
    toc_lists: Sequence[Sequence[TocEntry]],
    outline: Sequence[OutlineHeading],
    *,
    max_levels: int = 3,
) -> tuple[TocEntry, ...]:
    """Select, normalize, level-correct, and depth-filter TOC entries for TOC image rendering."""
    effective_max = max_levels if max_levels > 0 else 3
    selected = select_content_toc(toc_lists, outline)
    normalized = _normalize_selected_toc(selected, outline) if selected else []
    if not normalized and outline:
        normalized = _outline_to_toc_entries(outline)
    return tuple(
        entry
        for entry in normalized
        if entry.level <= effective_max and not looks_like_figure_caption(entry.title)
    )


def is_toc_block(
    text: str,
    *,
    class_text: str = "",
    style_text: str = "",
    drop_title_patterns: Sequence[str] = (),
) -> bool:
    """Return True when a filtered-HTML block should be classified as a TOC block."""
    combined_attr = f"{class_text} {style_text}"
    if _TOC_ATTR_TOKEN_RE.search(combined_attr) is not None:
        return True
    if TOC_ENTRY_RE.search(text) is not None:
        return True
    if text in drop_title_patterns:
        return True
    compact = re.sub(r"\s+", "", text)
    return compact in TOC_COMPACT_TITLES
