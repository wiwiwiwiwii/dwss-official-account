"""Word HTML size-budget compression and re-exported perceptual image codecs.

Implements Opus 5.6 A-8 single-pass Word HTML image budgeting and delegates
PSNR/JPEG/PNG encoding (`cascade_v2`, ADR-007) to `image_codec.py`.
"""

from __future__ import annotations

import base64
import binascii
import io
import re
from collections.abc import Callable
from dataclasses import dataclass
from html.parser import HTMLParser

from PIL import Image

from report_to_wechat.adapters.image_render.image_codec import (
    PSNR_MIN as PSNR_MIN,
    encode_jpeg as encode_jpeg,
    encode_near_lossless as encode_near_lossless,
    psnr as psnr,
    reoptimize_png_bytes as reoptimize_png_bytes,
)
from report_to_wechat.adapters.image_render.png_flatten import flatten_pil_image
from report_to_wechat.domain.self_check import (
    LIMIT_BYTES as LIMIT_BYTES,
    TARGET_BYTES as TARGET_BYTES,
    format_size_mb,
    oversize_warning,
)

MIN_IMAGE_BYTES = 20 * 1024
MAX_WORD_IMAGE_WIDTH = 1600
_ATTR_RE = re.compile(r"""([^\s=/<>]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?""")
_DATA_RE = re.compile(r"data:image/[^;,]+;base64,", re.IGNORECASE)
_WS_RE = re.compile(r"\s")


@dataclass(frozen=True, slots=True)
class WordImageScan:
    """Single-pass scan of embedded `data:image/...;base64,...` sources in Word HTML."""

    sources: dict[str, tuple[tuple[int, int], ...]]
    decoded: dict[str, bytes]
    candidate_count: int


def format_size(size_bytes: int) -> str:
    """Format byte count in binary megabytes (MiB) to one decimal place."""
    return format_size_mb(size_bytes)


class _ImageSourceParser(HTMLParser):
    def __init__(self, html: str) -> None:
        super().__init__(convert_charrefs=False)
        self._line_starts = [0] + [match.end() for match in re.finditer("\n", html)]
        self.sources: dict[str, list[tuple[int, int]]] = {}
        self.feed(html)

    def handle_starttag(
        self,
        tag: str,
        attrs: list[tuple[str, str | None]],
    ) -> None:
        raw = self.get_starttag_text()
        if raw is None:
            return
        line, column = self.getpos()
        offset = self._line_starts[line - 1] + column
        for match in _ATTR_RE.finditer(raw):
            if match.group(1).lower() != "src":
                continue
            group = next(
                (num for num in (2, 3, 4) if match.group(num) is not None),
                None,
            )
            if group is None:
                continue
            uri = match.group(group)
            if _DATA_RE.match(uri):
                start, end = match.span(group)
                self.sources.setdefault(uri, []).append((offset + start, offset + end))

    def handle_startendtag(
        self,
        tag: str,
        attrs: list[tuple[str, str | None]],
    ) -> None:
        self.handle_starttag(tag, attrs)


def _decode_data_uri(uri: str) -> bytes | None:
    payload = uri.split(",", 1)[1]
    cleaned = _WS_RE.sub("", payload) if _WS_RE.search(payload) is not None else payload
    try:
        return base64.b64decode(cleaned, validate=True)
    except (binascii.Error, ValueError):
        return None


def scan_word_images(html: str) -> WordImageScan:
    """Scan Word HTML once for embedded data-URI images >= `MIN_IMAGE_BYTES`."""
    try:
        raw_sources = _ImageSourceParser(html).sources
    except ValueError:
        return WordImageScan(sources={}, decoded={}, candidate_count=0)
    sources = {uri: tuple(spans) for uri, spans in raw_sources.items()}
    decoded: dict[str, bytes] = {}
    for uri in sources:
        data = _decode_data_uri(uri)
        if data is not None and len(data) >= MIN_IMAGE_BYTES:
            decoded[uri] = data
    return WordImageScan(
        sources=sources,
        decoded=decoded,
        candidate_count=len(decoded),
    )


def _reencode_word_image(original: bytes) -> tuple[str, bytes] | None:
    try:
        with Image.open(io.BytesIO(original)) as image:
            is_jpeg = image.format == "JPEG"
            rgb = flatten_pil_image(image)
        if rgb.width > MAX_WORD_IMAGE_WIDTH:
            new_h = max(1, round(rgb.height * MAX_WORD_IMAGE_WIDTH / rgb.width))
            rgb = rgb.resize((MAX_WORD_IMAGE_WIDTH, new_h), Image.Resampling.LANCZOS)
        if is_jpeg:
            return "image/jpeg", encode_jpeg(rgb, 82)
        return encode_near_lossless(rgb, jpeg_quality=85)
    except (OSError, ValueError, RuntimeError):
        return None


def _apply_replacements(
    html: str,
    sources: dict[str, tuple[tuple[int, int], ...]],
    replacements: dict[str, str],
) -> str:
    edits = sorted(
        (start, end, replacements[uri])
        for uri in replacements
        for start, end in sources[uri]
    )
    chunks: list[str] = []
    position = 0
    for start, end, replacement in edits:
        chunks.extend((html[position:start], replacement))
        position = end
    chunks.append(html[position:])
    return "".join(chunks)


def _try_compress_uri(uri: str, original: bytes) -> tuple[str, int] | None:
    encoded = _reencode_word_image(original)
    if encoded is None:
        return None
    mime, data = encoded
    if len(data) >= len(original):
        return None
    replacement = f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"
    saved_bytes = len(uri.encode("utf-8")) - len(replacement.encode("utf-8"))
    if saved_bytes <= 0:
        return None
    return replacement, saved_bytes


def compress_word_html(
    html: str,
    *,
    scan_result: WordImageScan | None = None,
    on_progress: Callable[[str], None] | None = None,
    target_bytes: int = TARGET_BYTES,
) -> str:
    """Re-encode largest embedded Word images serially until UTF-8 size <= `target_bytes`.

    Returns `html` byte-identical when already within `target_bytes`.
    """
    original_size = len(html.encode("utf-8"))
    if original_size <= target_bytes:
        return html
    scan = scan_word_images(html) if scan_result is None else scan_result
    if not scan.decoded:
        return html
    replacements: dict[str, str] = {}
    total_size = original_size
    ordered_uris = sorted(
        scan.decoded,
        key=lambda uri: len(scan.decoded[uri]),
        reverse=True,
    )
    for uri in ordered_uris:
        if total_size <= target_bytes:
            break
        compressed = _try_compress_uri(uri, scan.decoded[uri])
        if compressed is None:
            continue
        replacement, saved_bytes = compressed
        replacements[uri] = replacement
        total_size -= saved_bytes * len(scan.sources[uri])
    if not replacements:
        return html
    updated = _apply_replacements(html, scan.sources, replacements)
    if on_progress is not None:
        final_size = len(updated.encode("utf-8"))
        on_progress(
            f"体积控制：成品 {format_size(original_size)} 超过 9 MB，"
            f"已重压 {len(replacements)} 张图片，成品 {format_size(final_size)}"
        )
    return updated


def warn_if_oversize(
    size_bytes: int,
    *,
    on_note: Callable[[str], None] | None = None,
    limit_bytes: int = LIMIT_BYTES,
) -> str | None:
    """Return oversize warning string when `size_bytes > limit_bytes` and optionally log it."""
    warning = oversize_warning(size_bytes, limit_bytes=limit_bytes)
    if warning is not None and on_note is not None:
        on_note(warning)
    return warning
