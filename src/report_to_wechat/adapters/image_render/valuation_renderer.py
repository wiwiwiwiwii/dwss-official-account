"""PNG renderer for 11-column weekly valuation tables with dynamic multi-line headers."""

from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path

from PIL import Image, ImageDraw

from report_to_wechat.adapters.image_render.fonts import (
    FontObject,
    load_font,
    resolve_font_faces,
)
from report_to_wechat.adapters.image_render.valuation_parser import (
    ValuationData,
    extract_valuation_from_docx,
)
from report_to_wechat.app.ports import FontResolver

BODY_FONT_PX = 15
TITLE_FONT_PX = 19
HEADER_FONT_PX = 15
NOTE_FONT_SCALE = 0.8
SS = 2

ROW_PAD_Y = 7
CELL_PAD_X = 10
MIN_COL_W = 42
MAX_VALUATION_PX = 60_000_000

C_TITLE_BG = (31, 78, 121)
C_TITLE_FG = (255, 255, 255)
C_HEAD_BG = (46, 90, 156)
C_HEAD_FG = (255, 255, 255)
C_SECTION_BG = (218, 230, 244)
C_SECTION_FG = (31, 78, 121)
C_ROW_A = (255, 255, 255)
C_ROW_B = (242, 246, 252)
C_BODY_FG = (33, 37, 41)
C_BORDER = (200, 210, 224)
C_HEAD_DIVIDER = (120, 150, 200)
C_NOTE_FG = (90, 90, 90)
C_NOTE_BG = (250, 251, 253)

RATING_COLORS: dict[str, tuple[int, int, int]] = {
    "买入": (192, 57, 43),
    "增持": (211, 84, 0),
    "中性": (120, 120, 120),
    "减持": (39, 110, 60),
    "卖出": (39, 110, 60),
}
C_RATING_DEFAULT = (120, 120, 120)

_UNIT_TAIL_RE = re.compile(r"^([^（()）]+)([（(][^（()）]*[）)])\s*$")
_UNIT_SUFFIX_RE = re.compile(r"^([^（()）]+)([（(][^（()）]*[）)])\s*(\S.*)$")


@dataclass(frozen=True, slots=True)
class _ColumnLayout:
    col_sub: tuple[str, ...]
    align: tuple[str, ...]
    spans: tuple[tuple[int, int, str], ...]
    merged_top: frozenset[int]


@dataclass(frozen=True, slots=True)
class _RenderFonts:
    body: FontObject
    bold: FontObject
    head: FontObject
    title: FontObject
    note: FontObject
    probe: ImageDraw.ImageDraw


@dataclass(frozen=True, slots=True)
class _RenderDims:
    col_x: list[int]
    total_w: int
    total_h: int
    title_h: int
    group_h: int
    head_total: int
    notes_h: int
    note_line_h: int
    note_lines: list[str]
    line_h: int
    body_line_step: int
    pad_x: int
    pad_y: int


@dataclass(frozen=True, slots=True)
class _CellBox:
    x0: int
    x1: int
    y0: int
    y1: int
    text: str
    font: FontObject
    color: tuple[int, int, int]
    align: str


def _font_px(font: FontObject) -> int:
    size = getattr(font, "size", BODY_FONT_PX * SS)
    return int(size) if isinstance(size, (int, float)) else BODY_FONT_PX * SS


def stack_unit(label: str) -> str:
    """Split `name (unit) [date]` header labels onto 2 or 3 stacked lines."""
    flat = label.replace("\n", "")
    match = _UNIT_TAIL_RE.match(flat)
    if match and match.group(1):
        return match.group(1) + "\n" + match.group(2)
    match = _UNIT_SUFFIX_RE.match(flat)
    if match and match.group(1):
        return f"{match.group(1)}\n{match.group(2)}\n{match.group(3)}"
    lines = [line.strip() for line in label.split("\n") if line.strip()]
    if "\n" in label and lines:
        return "\n".join(lines)
    return flat


def _stack_label(label: str) -> str:
    flat = label.replace("\n", "")
    return flat[:2] + "\n" + flat[2:] if len(flat) == 4 else flat


def _column_layout(data: ValuationData) -> _ColumnLayout:
    if data.ncols != 11:
        raise ValueError(
            f"valuation table has {data.ncols} logical columns; expected 11"
        )
    gh, yrs = data.group_header, data.year_labels
    c2, c3 = stack_unit(gh[2]), stack_unit(gh[3])
    rating = gh[10] if "\n" in gh[10] else _stack_label(gh[10])
    col_sub = ("", "", "", "", yrs[0], yrs[1], yrs[2], yrs[0], yrs[1], yrs[2], "")
    spans = (
        (0, 1, gh[0]),
        (1, 1, gh[1]),
        (2, 1, c2),
        (3, 1, c3),
        (4, 3, gh[4]),
        (7, 3, gh[7]),
        (10, 1, rating),
    )
    return _ColumnLayout(
        col_sub=col_sub,
        align=("c",) * 11,
        spans=spans,
        merged_top=frozenset((0, 1, 2, 3, 10)),
    )


def header_band_heights(
    group_lines: int,
    merged_lines: int,
    head_h: int,
    line_step: int,
    pad_y: int,
) -> tuple[int, int]:
    """Compute `(group_h, head_total)` in supersampled pixels for dynamic valuation headers."""
    group_h = head_h + (group_lines - 1) * line_step
    need_total = max(merged_lines * line_step + 2 * pad_y, group_h + head_h)
    return group_h, max(head_h * 2, need_total)


def _load_fonts(resolver: FontResolver | None) -> _RenderFonts:
    faces = resolve_font_faces(resolver)
    reg_p, reg_i = (faces[0].path, faces[0].index) if faces is not None else (None, 0)
    bold_p, bold_i = (faces[1].path, faces[1].index) if faces is not None else (None, 0)
    note_px = max(1, round(BODY_FONT_PX * NOTE_FONT_SCALE)) * SS
    return _RenderFonts(
        body=load_font(reg_p, BODY_FONT_PX * SS, index=reg_i, resolver=resolver),
        bold=load_font(bold_p, BODY_FONT_PX * SS, index=bold_i, resolver=resolver),
        head=load_font(bold_p, HEADER_FONT_PX * SS, index=bold_i, resolver=resolver),
        title=load_font(bold_p, TITLE_FONT_PX * SS, index=bold_i, resolver=resolver),
        note=load_font(reg_p, note_px, index=reg_i, resolver=resolver),
        probe=ImageDraw.Draw(Image.new("RGB", (10, 10))),
    )


def _tw(probe: ImageDraw.ImageDraw, text: str, font: FontObject) -> float:
    return max(
        (float(probe.textlength(ln, font=font)) for ln in text.split("\n")),
        default=0.0,
    )


def _apply_header_widths(
    col_w: list[float],
    layout: _ColumnLayout,
    fonts: _RenderFonts,
    pad_x: int,
) -> None:
    for c, sub in enumerate(layout.col_sub):
        if sub:
            col_w[c] = max(col_w[c], _tw(fonts.probe, sub, fonts.head) + 2 * pad_x)
    for start, span, text in layout.spans:
        need = _tw(fonts.probe, text, fonts.head) + 2 * pad_x
        if span == 1:
            col_w[start] = max(col_w[start], need)
            continue
        have = sum(col_w[start : start + span])
        if need > have:
            add = (need - have) / span
            for c in range(start, start + span):
                col_w[c] += add


def _compute_col_x(
    data: ValuationData,
    layout: _ColumnLayout,
    fonts: _RenderFonts,
    pad_x: int,
) -> list[int]:
    col_w = [float(MIN_COL_W * SS)] * data.ncols
    for _, rows in data.sections:
        for row in rows:
            for c in range(data.ncols):
                col_w[c] = max(
                    col_w[c], _tw(fonts.probe, row[c], fonts.body) + 2 * pad_x
                )
    _apply_header_widths(col_w, layout, fonts, pad_x)
    col_x = [0]
    for w in col_w:
        col_x.append(col_x[-1] + round(w))
    return col_x


def _wrap_notes(
    probe: ImageDraw.ImageDraw,
    notes_text: str,
    font: FontObject,
    max_w: float,
) -> list[str]:
    lines: list[str] = []
    for raw_seg in notes_text.split("\n"):
        seg = raw_seg.strip()
        if not seg:
            lines.append("")
            continue
        cur = ""
        for ch in seg:
            if _tw(probe, cur + ch, font) <= max_w:
                cur += ch
            else:
                lines.append(cur)
                cur = ch
        lines.append(cur)
    return lines


def _body_row_h(values: Sequence[str], line_h: int, body_line_step: int) -> int:
    max_lines = max((len(text.split("\n")) for text in values), default=1)
    return line_h + (max_lines - 1) * body_line_step


def _header_heights_for_layout(
    layout: _ColumnLayout,
    head_font: FontObject,
    pad_y: int,
) -> tuple[int, int]:
    head_h = HEADER_FONT_PX * SS + 2 * pad_y
    head_step = _font_px(head_font) + 2 * SS
    group_lines = max(
        (len(t.split("\n")) for _, sp, t in layout.spans if sp > 1),
        default=1,
    )
    merged_lines = max(
        (
            len(t.split("\n"))
            for st, sp, t in layout.spans
            if st in layout.merged_top and sp == 1
        ),
        default=1,
    )
    return header_band_heights(group_lines, merged_lines, head_h, head_step, pad_y)


def _total_body_height(data: ValuationData, line_h: int, body_step: int) -> int:
    total = 0
    for name, rows in data.sections:
        if name:
            total += _body_row_h([name], line_h, body_step)
        total += sum(_body_row_h(row, line_h, body_step) for row in rows)
    return total


def _compute_dims(
    data: ValuationData,
    layout: _ColumnLayout,
    fonts: _RenderFonts,
    *,
    draw_title: bool,
    draw_notes: bool,
) -> _RenderDims:
    pad_x, pad_y = CELL_PAD_X * SS, ROW_PAD_Y * SS
    col_x = _compute_col_x(data, layout, fonts, pad_x)
    total_w = col_x[-1]
    line_h = BODY_FONT_PX * SS + 2 * pad_y
    body_step = _font_px(fonts.body) + 2 * SS
    title_h = (TITLE_FONT_PX * SS + 2 * pad_y + 4 * SS) if draw_title else 0
    group_h, head_total = _header_heights_for_layout(layout, fonts.head, pad_y)
    note_line_h = max(1, round(BODY_FONT_PX * NOTE_FONT_SCALE)) * SS + 6 * SS
    notes_text = "\n".join(data.notes)
    note_lines = (
        _wrap_notes(fonts.probe, notes_text, fonts.note, float(total_w - 2 * pad_x))
        if (draw_notes and notes_text)
        else []
    )
    notes_h = (len(note_lines) * note_line_h + 2 * pad_y + 4 * SS) if note_lines else 0
    body_h = _total_body_height(data, line_h, body_step)
    return _RenderDims(
        col_x,
        total_w,
        title_h + head_total + body_h + notes_h,
        title_h,
        group_h,
        head_total,
        notes_h,
        note_line_h,
        note_lines,
        line_h,
        body_step,
        pad_x,
        pad_y,
    )


def _draw_cell_text(
    draw: ImageDraw.ImageDraw,
    probe: ImageDraw.ImageDraw,
    box: _CellBox,
    pad_x: int,
) -> None:
    if not box.text:
        return
    lines = box.text.split("\n")
    line_step = _font_px(box.font) + 2 * SS
    ty = box.y0 + (box.y1 - box.y0 - line_step * len(lines)) / 2 - SS
    for ln in lines:
        if box.align == "l":
            tx = float(box.x0 + pad_x)
        else:
            lw = _tw(probe, ln, box.font)
            tx = (
                box.x0 + (box.x1 - box.x0 - lw) / 2
                if box.align == "c"
                else box.x1 - pad_x - lw
            )
        draw.text((tx, ty), ln, font=box.font, fill=box.color)
        ty += line_step


def _draw_header_dividers(
    draw: ImageDraw.ImageDraw,
    layout: _ColumnLayout,
    dims: _RenderDims,
    head_y0: int,
) -> None:
    bw, gy, head_bottom = (
        max(1, SS // 2),
        head_y0 + dims.group_h,
        head_y0 + dims.head_total,
    )
    for start, span, _ in layout.spans:
        if span <= 1:
            continue
        x0, x1 = dims.col_x[start], dims.col_x[start + span]
        draw.line([x0, gy, x1, gy], fill=C_HEAD_DIVIDER, width=bw)
        for c in range(start + 1, start + span):
            cx = dims.col_x[c]
            draw.line([cx, gy, cx, head_bottom], fill=C_HEAD_DIVIDER, width=bw)


def _draw_header(
    draw: ImageDraw.ImageDraw,
    layout: _ColumnLayout,
    fonts: _RenderFonts,
    dims: _RenderDims,
    head_y0: int,
) -> None:
    draw.rectangle(
        [0, head_y0, dims.total_w, head_y0 + dims.head_total], fill=C_HEAD_BG
    )
    for start, span, text in layout.spans:
        x0, x1 = dims.col_x[start], dims.col_x[start + span]
        is_merged = start in layout.merged_top and span == 1
        y1 = head_y0 + (dims.head_total if is_merged else dims.group_h)
        box = _CellBox(x0, x1, head_y0, y1, text, fonts.head, C_HEAD_FG, "c")
        _draw_cell_text(draw, fonts.probe, box, dims.pad_x)
    for c, sub in enumerate(layout.col_sub):
        if sub:
            box = _CellBox(
                dims.col_x[c],
                dims.col_x[c + 1],
                head_y0 + dims.group_h,
                head_y0 + dims.head_total,
                sub,
                fonts.head,
                C_HEAD_FG,
                "c",
            )
            _draw_cell_text(draw, fonts.probe, box, dims.pad_x)
    _draw_header_dividers(draw, layout, dims, head_y0)


def _draw_data_row(
    draw: ImageDraw.ImageDraw,
    row: Sequence[str],
    y: int,
    row_meta: tuple[int, int, _ColumnLayout],
    ctx: tuple[_RenderFonts, _RenderDims],
) -> None:
    ri, row_h, layout = row_meta
    fonts, dims = ctx
    bg = C_ROW_A if ri % 2 == 0 else C_ROW_B
    draw.rectangle([0, y, dims.total_w, y + row_h], fill=bg)
    ncols = len(row)
    for c, val in enumerate(row):
        is_rating = c == ncols - 1
        color = (
            RATING_COLORS.get(val.strip(), C_RATING_DEFAULT) if is_rating else C_BODY_FG
        )
        font = fonts.bold if is_rating else fonts.body
        box = _CellBox(
            dims.col_x[c],
            dims.col_x[c + 1],
            y,
            y + row_h,
            val,
            font,
            color,
            layout.align[c],
        )
        _draw_cell_text(draw, fonts.probe, box, dims.pad_x)


def _draw_sections(
    draw: ImageDraw.ImageDraw,
    data: ValuationData,
    layout: _ColumnLayout,
    fonts: _RenderFonts,
    dims: _RenderDims,
) -> int:
    bw = max(1, SS // 2)
    y = dims.title_h + dims.head_total
    ri = 0
    for name, rows in data.sections:
        if name:
            row_h = _body_row_h([name], dims.line_h, dims.body_line_step)
            draw.rectangle([0, y, dims.total_w, y + row_h], fill=C_SECTION_BG)
            box = _CellBox(
                0, dims.total_w, y, y + row_h, name, fonts.bold, C_SECTION_FG, "l"
            )
            _draw_cell_text(draw, fonts.probe, box, dims.pad_x)
            draw.line([0, y, dims.total_w, y], fill=C_BORDER, width=bw)
            y += row_h
            ri = 0
        for row in rows:
            row_h = _body_row_h(row, dims.line_h, dims.body_line_step)
            _draw_data_row(draw, row, y, (ri, row_h, layout), (fonts, dims))
            y += row_h
            ri += 1
    return y


def _draw_grid_and_notes(
    draw: ImageDraw.ImageDraw,
    layout: _ColumnLayout,
    fonts: _RenderFonts,
    dims: _RenderDims,
    grid_bottom: int,
) -> None:
    bw = max(1, SS // 2)
    internal = {c for s, sp, _ in layout.spans if sp > 1 for c in range(s + 1, s + sp)}
    head_y0, head_bottom = dims.title_h, dims.title_h + dims.head_total
    for c in range(1, len(dims.col_x) - 1):
        top = head_bottom if c in internal else head_y0
        cx = dims.col_x[c]
        draw.line([cx, top, cx, grid_bottom], fill=C_BORDER, width=bw)
    draw.rectangle(
        [0, 0, dims.total_w - 1, dims.total_h - 1], outline=C_BORDER, width=bw
    )
    draw.line(
        [0, head_bottom, dims.total_w, head_bottom], fill=C_HEAD_DIVIDER, width=bw
    )
    if dims.note_lines:
        draw.rectangle(
            [0, grid_bottom, dims.total_w, grid_bottom + dims.notes_h], fill=C_NOTE_BG
        )
        ny = grid_bottom + dims.pad_y
        for ln in dims.note_lines:
            draw.text((dims.pad_x, ny), ln, font=fonts.note, fill=C_NOTE_FG)
            ny += dims.note_line_h


def render_valuation_table(
    data: ValuationData,
    out_path: Path | str,
    *,
    draw_title: bool = False,
    draw_notes: bool = False,
    resolver: FontResolver | None = None,
) -> tuple[Path, tuple[int, int]]:
    """Render parsed `ValuationData` to a PNG at `out_path`, returning `(Path, (w, h))`."""
    fonts = _load_fonts(resolver)
    layout = _column_layout(data)
    dims = _compute_dims(
        data, layout, fonts, draw_title=draw_title, draw_notes=draw_notes
    )
    if dims.total_w * dims.total_h > MAX_VALUATION_PX:
        raise ValueError(
            f"valuation table too large to render: {dims.total_w}x{dims.total_h}px"
        )
    img = Image.new("RGB", (dims.total_w, dims.total_h), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    if draw_title:
        draw.rectangle([0, 0, dims.total_w, dims.title_h], fill=C_TITLE_BG)
        title_box = _CellBox(
            0, dims.total_w, 0, dims.title_h, data.title, fonts.title, C_TITLE_FG, "c"
        )
        _draw_cell_text(draw, fonts.probe, title_box, dims.pad_x)
    _draw_header(draw, layout, fonts, dims, dims.title_h)
    grid_bottom = _draw_sections(draw, data, layout, fonts, dims)
    _draw_grid_and_notes(draw, layout, fonts, dims, grid_bottom)
    if SS != 1:
        img = img.resize(
            (dims.total_w // SS, dims.total_h // SS), Image.Resampling.LANCZOS
        )
    dest = Path(out_path)
    img.save(dest, "PNG")
    return dest, img.size


def render_valuation_from_docx(
    docx_path: Path,
    out_path: Path | str,
    *,
    keyword: str = "估值表",
    signature: tuple[tuple[str, ...], ...] | None = None,
    notes_re: re.Pattern[str] | None = None,
) -> tuple[Path, tuple[int, int], tuple[str, ...]] | None:
    """Locate, parse, and render the unique matching valuation table from `docx_path`.

    Returns `(out_path, size, notes)` on success, or None if no unique table matches.
    Raises `ValueError` when the matched table fails 11-column parsing or pixel limits.
    """
    data = extract_valuation_from_docx(
        docx_path, keyword=keyword, signature=signature, notes_re=notes_re
    )
    if data is None:
        return None
    path, size = render_valuation_table(data, out_path)
    return path, size, data.notes
