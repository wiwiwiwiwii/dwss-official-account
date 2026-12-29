"""Vertical tile composition and line estimation for weekly level-1 heading backgrounds.

Pure in-memory PNG pixel composition and CSS width estimation without filesystem I/O.
"""

from __future__ import annotations

import base64
import binascii
import html
import math
import re
from io import BytesIO

from PIL import Image

SRC_H = 78
SPLIT_ROW = 65
BOTTOM_FRAME_TOP_ROW = 67
TEXT_BOTTOM_GAP_PX = 12

_FRAME_ROW = 62
_INTERIOR_COLUMNS = (15, 351)
_TILE_DOT_ROWS = (32, 33, 32)
_TILE_BLANK_ROWS = (61, 62, 63, 64, 61)
TILE_H = len(_TILE_DOT_ROWS) + len(_TILE_BLANK_ROWS)

_DATA_PREFIX = "data:image/png;base64,"
_BR_RE = re.compile(r"<br\b[^>]*>", re.IGNORECASE)
_TAG_RE = re.compile(r"<[^>]*>")
_TOKEN_RE = re.compile(r"[!-~]+|\s|.", re.S)


def _build_tile(image: Image.Image) -> Image.Image:
    width = image.width
    left, right = _INTERIOR_COLUMNS
    tile = Image.new("RGBA", (width, TILE_H))
    for y, row in enumerate(_TILE_DOT_ROWS):
        tile.paste(image.crop((0, _FRAME_ROW, width, _FRAME_ROW + 1)), (0, y))
        tile.paste(image.crop((left, row, right, row + 1)), (left, y))
    for y, row in enumerate(_TILE_BLANK_ROWS, start=len(_TILE_DOT_ROWS)):
        tile.paste(image.crop((0, row, width, row + 1)), (0, y))
    return tile


def compose_weekly_heading_bg(png_bytes: bytes, repeats: int) -> bytes:
    """Insert `repeats` middle-band tiles before `SPLIT_ROW` and return RGBA PNG bytes.

    Output height is `SRC_H + TILE_H * repeats`; `repeats == 0` stays pixel-identical.
    Raises `ValueError` for `repeats < 0` or unexpected source height; `OSError` on bad PNG.
    """
    if repeats < 0:
        raise ValueError(
            f"weekly heading background repeats must be >= 0, got {repeats}"
        )
    with Image.open(BytesIO(png_bytes)) as source:
        image = source.convert("RGBA")
    if image.height != SRC_H:
        raise ValueError(
            f"weekly heading background height is {image.height}px, expected {SRC_H}px"
        )
    width = image.width
    tile = _build_tile(image)
    out = Image.new("RGBA", (width, SRC_H + TILE_H * repeats))
    out.paste(image.crop((0, 0, width, SPLIT_ROW)), (0, 0))
    for index in range(repeats):
        out.paste(tile, (0, SPLIT_ROW + TILE_H * index))
    out.paste(
        image.crop((0, SPLIT_ROW, width, SRC_H)),
        (0, SPLIT_ROW + TILE_H * repeats),
    )
    buffer = BytesIO()
    out.save(buffer, "PNG", optimize=True)
    return buffer.getvalue()


def is_builtin(bg_url: str, default_url: str, asset_bytes: bytes) -> bool:
    """Return True when `bg_url` matches `default_url` or embeds `asset_bytes` as PNG data URI."""
    if bg_url == default_url:
        return True
    if not bg_url.startswith(_DATA_PREFIX):
        return False
    try:
        return base64.b64decode(bg_url[len(_DATA_PREFIX) :], validate=True) == (
            asset_bytes
        )
    except (binascii.Error, ValueError):
        return False


def _char_width(ch: str, font_px: int) -> float:
    if ch.isspace() and ord(ch) < 128:
        return 0.3 * font_px
    if ord(ch) < 128:
        return 0.6 * font_px
    return 1.0 * font_px


def _text_width(text: str, font_px: int) -> float:
    return sum(_char_width(ch, font_px) for ch in text)


def _place_space(
    width: float,
    lines: int,
    used: float,
    line_width: float,
) -> tuple[int, float]:
    if used == 0:
        return lines, used
    if used + width > line_width:
        return lines + 1, 0.0
    return lines, used + width


def _place_word(
    token: str,
    lines: int,
    used: float,
    line_width: float,
    font_px: int,
) -> tuple[int, float]:
    width = _text_width(token, font_px)
    if used + width <= line_width:
        return lines, used + width
    if used > 0:
        lines, used = lines + 1, 0.0
    if width <= line_width:
        return lines, width
    for ch in token:
        ch_width = _char_width(ch, font_px)
        if used > 0 and used + ch_width > line_width:
            lines, used = lines + 1, ch_width
        else:
            used += ch_width
    return lines, used


def _estimate_segment_lines(segment: str, width_px: int, font_px: int) -> int:
    text = re.sub(r"\s+", " ", segment).strip()
    if _text_width(text, font_px) <= float(width_px):
        return 1
    line_width = max(float(font_px), float(width_px) - float(font_px))
    lines, used = 1, 0.0
    for token in _TOKEN_RE.findall(text):
        if token.isspace():
            lines, used = _place_space(
                _text_width(token, font_px),
                lines,
                used,
                line_width,
            )
        else:
            lines, used = _place_word(token, lines, used, line_width, font_px)
    return lines


def estimate_lines(text_html: str, width_px: int, font_px: int) -> int:
    """Estimate wrapped line count (>= 1) for a weekly heading inside `width_px` at `font_px`.

    Preserves explicit HTML `<br>` line breaks and calculates wrapping independently per line.
    """
    with_breaks = _BR_RE.sub("\n", text_html)
    plain = html.unescape(_TAG_RE.sub("", with_breaks))
    segments = plain.split("\n")
    if len(segments) == 1:
        return _estimate_segment_lines(segments[0], width_px, font_px)
    while len(segments) > 1 and not segments[0].strip():
        segments.pop(0)
    while len(segments) > 1 and not segments[-1].strip():
        segments.pop()
    return sum(_estimate_segment_lines(seg, width_px, font_px) for seg in segments)


def repeats_for(
    lines: int,
    *,
    line_px: int = 30,
    scale_v: float = 60 / SRC_H,
) -> int:
    """Return number of middle-band tile repeats needed to hold `lines` of text."""
    if lines <= 1:
        return 0
    return math.ceil((lines - 1) * line_px / (TILE_H * scale_v))


def box_min_height_px(repeats: int, *, base_height_px: int = 60) -> int:
    """Return CSS min-height (px) matching the aspect ratio after `repeats` tile insertions."""
    return round((SRC_H + TILE_H * repeats) * base_height_px / SRC_H)
