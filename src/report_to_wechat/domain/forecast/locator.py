"""Pure predicates and block locator for trailing 3-table (三大财务预测表) sections."""

from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import dataclass

FORECAST_KEYWORD = "三大财务预测表"
FORECAST_NAME_MAX = 16
FORECAST_NOTE_RE = re.compile(r"^注\s*\d*[：:]")
FORECAST_SOURCE_RE = re.compile(
    r"^(?:数据来源|资料来源|资料及数据来源|source|sources)\s*[：:]",
    re.IGNORECASE,
)
FORECAST_BOLD_STYLE_RE = re.compile(
    r"(?:^|;)\s*font-weight\s*:\s*(?:[6-9]00|bold)(?:\s*!important)?\s*(?:;|$)",
    re.IGNORECASE,
)
_BOLD_FONT_WEIGHT_VALUE_RE = re.compile(
    r"^(?:[6-9]00|bold)(?:\s*!important)?$",
    re.IGNORECASE,
)
_EMBEDDED_IMAGE_DATA_URI_RE = re.compile(
    r"^data:image/[a-z0-9.+-]+(?:;[a-z0-9.+=-]+)*,\s*\S+",
    re.IGNORECASE,
)
FORECAST_NAME_ALLOWED_RE = re.compile(
    r"^(?=.*[^\W_])(?:[^\W_]|[·・\-–—&.!！*+/／'’ 　])+$"
)


@dataclass(frozen=True)
class ForecastBlock:
    """Pure representation of a top-level HTML block for trailing forecast detection."""

    tag_name: str
    text: str
    all_text_bold: bool = False
    has_image: bool = False
    image_srcs: tuple[str, ...] = ()


def _compact_whitespace(text: str) -> str:
    return re.sub(r"\s+", "", text)


def _effective_inline_bold(style: str) -> bool | None:
    bold: bool | None = None
    for declaration in style.split(";"):
        if ":" not in declaration:
            continue
        prop, value = declaration.split(":", 1)
        if prop.strip().lower() != "font-weight":
            continue
        bold = _BOLD_FONT_WEIGHT_VALUE_RE.fullmatch(value.strip()) is not None
    return bold


def is_bold_element(tag_name: str, style: str = "") -> bool:
    """Return True if an HTML tag or its effective inline `font-weight` represents bold text."""
    inline_bold = _effective_inline_bold(style)
    if inline_bold is not None:
        return inline_bold
    return tag_name.lower() in ("b", "strong")


def is_all_text_bold(segments: Sequence[tuple[str, bool]]) -> bool:
    """Return True if every non-whitespace visible text segment is inside a bold node."""
    return all(inside_bold for text, inside_bold in segments if text.strip())


def is_forecast_note_like(text: str) -> bool:
    """Return True for empty blocks, source-attribution lines, or numbered notes."""
    compact = _compact_whitespace(text)
    if not compact:
        return True
    return bool(FORECAST_SOURCE_RE.match(compact) or FORECAST_NOTE_RE.match(compact))


def is_forecast_name_like(prefix: str) -> bool:
    """Return True if the prefix before `三大财务预测表` is empty or a 2..16 char short name."""
    if not prefix:
        return True
    return 2 <= len(prefix) <= FORECAST_NAME_MAX and bool(
        FORECAST_NAME_ALLOWED_RE.match(prefix)
    )


def is_forecast_heading(text: str, *, all_text_bold: bool) -> bool:
    """Return True if a block is a fully bold trailing 3-table heading candidate."""
    compact = _compact_whitespace(text)
    if not compact.endswith(FORECAST_KEYWORD) or is_forecast_note_like(compact):
        return False
    prefix = compact[: -len(FORECAST_KEYWORD)]
    return is_forecast_name_like(prefix) and all_text_bold


def _tail_is_valid_forecast(tail_blocks: Sequence[ForecastBlock]) -> bool:
    has_image = False
    for tail in tail_blocks:
        if tail.tag_name != "p":
            return False
        tail_text = _compact_whitespace(tail.text)
        if tail.has_image:
            if tail_text or not tail.image_srcs:
                return False
            has_image = True
        elif not is_forecast_note_like(tail_text):
            return False
    return has_image


def locate_forecast_start(blocks: Sequence[ForecastBlock]) -> int | None:
    """Locate the start index of the trailing 3-table block slice, or None.

    Only the earliest fully bold heading candidate is tested; if non-image/non-note
    content follows it, verification fails closed and returns None.
    """
    for start, block in enumerate(blocks):
        if block.tag_name != "p" or not is_forecast_heading(
            block.text, all_text_bold=block.all_text_bold
        ):
            continue
        return start if _tail_is_valid_forecast(blocks[start + 1 :]) else None
    return None


def _is_embedded_image_data_uri(src: str) -> bool:
    return _EMBEDDED_IMAGE_DATA_URI_RE.match(src.strip()) is not None


def validate_forecast_images(blocks: Sequence[ForecastBlock]) -> str | None:
    """Verify every image in an extracted 3-table slice has a non-empty embedded `data:image/` URI."""
    for block in blocks:
        if block.has_image and not block.image_srcs:
            return "三表区块里有未内嵌的图片，为免附上残缺的三表而放弃。"
        for src in block.image_srcs:
            if not _is_embedded_image_data_uri(src):
                return "三表区块里有未内嵌的图片，为免附上残缺的三表而放弃。"
    return None
