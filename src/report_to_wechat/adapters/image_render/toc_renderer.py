"""Table of contents to PNG renderer with fast wrapping and thread-local font cache."""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path

from PIL import Image, ImageDraw

from report_to_wechat.adapters.image_render.fonts import (
    FontObject,
    load_font,
    resolve_font_faces,
)
from report_to_wechat.app.ports import FontResolver
from report_to_wechat.domain.wechat_style import TocEntry

SS = 2
PAD = 24
TITLE_BAR_H = 44
TITLE_FONT_PX = 19
L1_FONT_PX = 15
SUB_FONT_PX = 14
PAGE_FONT_PX = 14
INDENT_STEP = 26
ROW_VPAD = 8
LINE_GAP = 4
L1_TOP_GAP = 12
LEADER_GAP = 8
LEADER_MIN = 30
MIN_W = 680
MAX_W = 1080
MAX_PX = 40_000_000

C_BAR_BG = (46, 90, 156)
C_BAR_FG = (255, 255, 255)
C_L1_FG = (38, 74, 130)
C_SUB_FG = (51, 55, 61)
C_LEADER = (178, 190, 206)
C_PAGE_FG = (90, 99, 115)
C_BG = (255, 255, 255)

_WRAP_MARGIN_RATIO = 0.85


@dataclass(frozen=True, slots=True)
class TocRenderOptions:
    """Display options for TOC image rendering."""

    title: str = "目录"
    show_title_bar: bool = True
    show_page_numbers: bool = True


@dataclass(frozen=True, slots=True)
class _TocMetrics:
    scale: int
    pad: int
    indent_step: int
    row_vpad: int
    line_gap: int
    l1_top_gap: int
    leader_gap: int
    leader_min: int
    title_bar_h: int
    f_title: FontObject
    f_l1: FontObject
    f_sub: FontObject
    f_page: FontObject
    probe: ImageDraw.ImageDraw
    char_widths: dict[int, dict[str, float]]


@dataclass(frozen=True, slots=True)
class _TocRow:
    indent: int
    font: FontObject
    color: tuple[int, int, int]
    lines: list[str]
    page: str | None
    is_l1: bool


@dataclass(frozen=True, slots=True)
class _TocGeometry:
    width: int
    right_edge: int
    leader_right: float
    has_page: bool


def _font_px(font: FontObject) -> int:
    size = getattr(font, "size", SUB_FONT_PX * SS)
    return int(size) if isinstance(size, (int, float)) else SUB_FONT_PX * SS


def _measure(metrics: _TocMetrics, text: str, font: FontObject) -> float:
    return float(metrics.probe.textlength(text, font=font))


def _char_w(metrics: _TocMetrics, ch: str, font: FontObject) -> float:
    bucket = metrics.char_widths.setdefault(id(font), {})
    width = bucket.get(ch)
    if width is None:
        width = float(metrics.probe.textlength(ch, font=font))
        bucket[ch] = width
    return width


def _normalize_title(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _parse_options(
    opts: TocRenderOptions | Mapping[str, object] | None,
) -> TocRenderOptions:
    if isinstance(opts, TocRenderOptions):
        return TocRenderOptions(
            title=_normalize_title(opts.title),
            show_title_bar=opts.show_title_bar,
            show_page_numbers=opts.show_page_numbers,
        )
    if opts is None:
        return TocRenderOptions()
    return TocRenderOptions(
        title=_normalize_title(str(opts.get("title", "目录") or "")),
        show_title_bar=bool(opts.get("show_title_bar", True)),
        show_page_numbers=bool(opts.get("show_page_numbers", True)),
    )


def _parse_entry(item: TocEntry | Mapping[str, object]) -> TocEntry | None:
    if isinstance(item, TocEntry):
        title = _normalize_title(item.title)
        return (
            TocEntry(level=max(1, item.level), title=title, page=item.page)
            if title
            else None
        )
    title = _normalize_title(str(item.get("title", "")))
    if not title:
        return None
    raw_level = item.get("level", 1)
    level = int(raw_level) if isinstance(raw_level, (int, float, str)) else 1
    raw_page = item.get("page")
    page: int | None = None
    if isinstance(raw_page, int) and not isinstance(raw_page, bool):
        page = raw_page
    elif isinstance(raw_page, str) and raw_page.isdigit():
        page = int(raw_page)
    return TocEntry(level=max(1, level), title=title, page=page)


def _build_metrics(resolver: FontResolver | None) -> _TocMetrics:
    faces = resolve_font_faces(resolver)
    reg_p, reg_i = (faces[0].path, faces[0].index) if faces is not None else (None, 0)
    bold_p, bold_i = (faces[1].path, faces[1].index) if faces is not None else (None, 0)
    s = SS
    return _TocMetrics(
        scale=s,
        pad=PAD * s,
        indent_step=INDENT_STEP * s,
        row_vpad=ROW_VPAD * s,
        line_gap=LINE_GAP * s,
        l1_top_gap=L1_TOP_GAP * s,
        leader_gap=LEADER_GAP * s,
        leader_min=LEADER_MIN * s,
        title_bar_h=TITLE_BAR_H * s,
        f_title=load_font(bold_p, TITLE_FONT_PX * s, index=bold_i, resolver=resolver),
        f_l1=load_font(bold_p, L1_FONT_PX * s, index=bold_i, resolver=resolver),
        f_sub=load_font(reg_p, SUB_FONT_PX * s, index=reg_i, resolver=resolver),
        f_page=load_font(reg_p, PAGE_FONT_PX * s, index=reg_i, resolver=resolver),
        probe=ImageDraw.Draw(Image.new("RGB", (4, 4))),
        char_widths={},
    )


def _wrap_title(
    metrics: _TocMetrics,
    text: str,
    font: FontObject,
    max_w: float,
) -> list[str]:
    cleaned = re.sub(r"\s+", " ", text).strip()
    if not cleaned:
        return [""]
    if _measure(metrics, cleaned, font) <= max_w:
        return [cleaned]
    out: list[str] = []
    cur = ""
    est_w = 0.0
    threshold = max_w * _WRAP_MARGIN_RATIO
    for ch in cleaned:
        ch_w = _char_w(metrics, ch, font)
        if not cur:
            cur = ch
            est_w = ch_w
            continue
        if est_w + ch_w <= threshold:
            cur += ch
            est_w += ch_w
            continue
        exact_w = _measure(metrics, cur + ch, font)
        if exact_w > max_w:
            out.append(cur)
            cur = ch
            est_w = ch_w
        else:
            cur += ch
            est_w = exact_w
    if cur:
        out.append(cur)
    return out or [""]


def _compute_geometry(
    entries: list[TocEntry],
    options: TocRenderOptions,
    metrics: _TocMetrics,
) -> _TocGeometry:
    has_page = options.show_page_numbers and any(e.page is not None for e in entries)
    page_w = 0.0
    if has_page:
        for entry in entries:
            if entry.page is not None:
                page_w = max(page_w, _measure(metrics, str(entry.page), metrics.f_page))
    page_col = (
        (metrics.leader_gap + metrics.leader_min + metrics.leader_gap + page_w)
        if has_page
        else 0.0
    )
    natural = 0.0
    for entry in entries:
        indent = metrics.pad + (entry.level - 1) * metrics.indent_step
        font = metrics.f_l1 if entry.level <= 1 else metrics.f_sub
        natural = max(natural, indent + _measure(metrics, entry.title, font))
    width = int(
        min(
            max(natural + page_col + metrics.pad, MIN_W * metrics.scale),
            MAX_W * metrics.scale,
        )
    )
    right_edge = width - metrics.pad
    leader_right = (
        (right_edge - page_w - metrics.leader_gap) if has_page else float(right_edge)
    )
    return _TocGeometry(
        width=width,
        right_edge=right_edge,
        leader_right=leader_right,
        has_page=has_page,
    )


def _build_rows(
    entries: list[TocEntry],
    geom: _TocGeometry,
    metrics: _TocMetrics,
) -> list[_TocRow]:
    rows: list[_TocRow] = []
    for entry in entries:
        indent = metrics.pad + (entry.level - 1) * metrics.indent_step
        is_l1 = entry.level <= 1
        font = metrics.f_l1 if is_l1 else metrics.f_sub
        color = C_L1_FG if is_l1 else C_SUB_FG
        page_str = (
            str(entry.page) if (geom.has_page and entry.page is not None) else None
        )
        budget = (
            (geom.leader_right - metrics.leader_gap) - indent
            if page_str is not None
            else float(geom.right_edge - indent)
        )
        budget = max(budget, float(60 * metrics.scale))
        lines = _wrap_title(metrics, entry.title, font, budget)
        rows.append(
            _TocRow(
                indent=indent,
                font=font,
                color=color,
                lines=lines,
                page=page_str,
                is_l1=is_l1,
            )
        )
    return rows


def _row_text_h(row: _TocRow, line_gap: int) -> int:
    count = len(row.lines)
    return count * _font_px(row.font) + (count - 1) * line_gap


def _measure_total_height(
    rows: list[_TocRow],
    options: TocRenderOptions,
    metrics: _TocMetrics,
) -> int:
    total_h = float(metrics.title_bar_h if options.show_title_bar else metrics.pad)
    for idx, row in enumerate(rows):
        if row.is_l1 and idx > 0:
            total_h += metrics.l1_top_gap
        total_h += (
            metrics.row_vpad + _row_text_h(row, metrics.line_gap) + metrics.row_vpad
        )
    total_h += metrics.pad
    return int(total_h)


def _draw_leaders(
    draw: ImageDraw.ImageDraw,
    x0: float,
    x1: float,
    yc: float,
    scale: int,
) -> None:
    if x1 - x0 < 4 * scale:
        return
    dot_r = max(1, round(1.1 * scale))
    step = max(5 * scale, dot_r * 5)
    x = x0
    while x <= x1:
        draw.ellipse([x, yc - dot_r, x + 2 * dot_r, yc + dot_r], fill=C_LEADER)
        x += step


def _draw_title_bar(
    draw: ImageDraw.ImageDraw,
    width: int,
    options: TocRenderOptions,
    metrics: _TocMetrics,
) -> int:
    if not options.show_title_bar:
        return metrics.pad
    draw.rectangle([0, 0, width, metrics.title_bar_h], fill=C_BAR_BG)
    if options.title:
        tt_w = _measure(metrics, options.title, metrics.f_title)
        title_px = _font_px(metrics.f_title)
        draw.text(
            ((width - tt_w) / 2, (metrics.title_bar_h - title_px) / 2 - metrics.scale),
            options.title,
            font=metrics.f_title,
            fill=C_BAR_FG,
        )
    return metrics.title_bar_h


def _draw_rows(
    draw: ImageDraw.ImageDraw,
    rows: list[_TocRow],
    start_y: int,
    geom: _TocGeometry,
    metrics: _TocMetrics,
) -> None:
    y = start_y
    page_px = _font_px(metrics.f_page)
    for idx, row in enumerate(rows):
        if row.is_l1 and idx > 0:
            y += metrics.l1_top_gap
        y += metrics.row_vpad
        font_px = _font_px(row.font)
        last_line = len(row.lines) - 1
        for line_idx, line in enumerate(row.lines):
            ty = y + line_idx * (font_px + metrics.line_gap)
            draw.text((row.indent, ty), line, font=row.font, fill=row.color)
            if line_idx == last_line and row.page is not None:
                lx0 = (
                    row.indent + _measure(metrics, line, row.font) + metrics.leader_gap
                )
                lx1 = geom.leader_right - metrics.leader_gap
                _draw_leaders(draw, lx0, lx1, ty + font_px * 0.72, metrics.scale)
                px = geom.right_edge - _measure(metrics, row.page, metrics.f_page)
                draw.text(
                    (px, ty + (font_px - page_px)),
                    row.page,
                    font=metrics.f_page,
                    fill=C_PAGE_FG,
                )
        y += _row_text_h(row, metrics.line_gap) + metrics.row_vpad


def render_toc(
    entries: Sequence[TocEntry | Mapping[str, object]],
    out_path: Path | str,
    *,
    opts: TocRenderOptions | Mapping[str, object] | None = None,
    resolver: FontResolver | None = None,
) -> tuple[Path, tuple[int, int]]:
    """Render content TOC `entries` into a PNG at `out_path`, returning `(Path, (w, h))`.

    Raises `ValueError` when `entries` has no non-empty titles or exceeds `MAX_PX`.
    """
    options = _parse_options(opts)
    parsed = [entry for item in entries if (entry := _parse_entry(item)) is not None]
    if not parsed:
        raise ValueError("empty toc entries")
    metrics = _build_metrics(resolver)
    geom = _compute_geometry(parsed, options, metrics)
    rows = _build_rows(parsed, geom, metrics)
    total_h = _measure_total_height(rows, options, metrics)
    if geom.width * total_h > MAX_PX:
        raise ValueError(f"toc image too large to render: {geom.width}x{total_h}px")
    img = Image.new("RGB", (geom.width, total_h), C_BG)
    draw = ImageDraw.Draw(img)
    start_y = _draw_title_bar(draw, geom.width, options, metrics)
    _draw_rows(draw, rows, start_y, geom, metrics)
    if SS != 1:
        img = img.resize(
            (max(1, geom.width // SS), max(1, total_h // SS)),
            Image.Resampling.LANCZOS,
        )
    dest = Path(out_path)
    img.save(dest, "PNG")
    return dest, img.size
