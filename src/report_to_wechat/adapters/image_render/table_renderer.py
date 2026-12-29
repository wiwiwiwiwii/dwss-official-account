"""Generic data table to PNG renderer with fast exact wrapping and parallel batch rendering.

Applies Opus 5.6 A-7:
- Whole-line fast path + per-char width cache with exact `textlength` boundary checks.
- Skips unused `textlength` calls when `align == "l"`.
- Thread-local Pillow font cache via `fonts.load_font`.
- Context-managed thumbnail loading so image file handles never leak.
- Optional bounded `ThreadPoolExecutor` batch rendering (`render_tables_parallel`).
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path

from PIL import Image, ImageDraw

from report_to_wechat.adapters.image_render.fonts import (
    FontObject,
    load_font,
    resolve_font_faces,
)
from report_to_wechat.adapters.image_render.png_flatten import has_transparency
from report_to_wechat.adapters.image_render.table_layout import (
    TableCellSpec,
    TableRenderRequest,
    TableRenderResult,
    TableSpec,
    normalize_table_spec,
    scale_columns_to_max,
)
from report_to_wechat.app.ports import FontResolver

BODY_FONT_PX = 14
HEADER_FONT_PX = 14
SS = 2

ROW_PAD_Y = 7
CELL_PAD_X = 9
MIN_COL_W = 34
MAX_COL_W = 300
LINE_GAP = 3
SHOW_VGRID = False

THUMB_H = 56
MAX_TABLE_W = 1600
MAX_TABLE_PX = 60_000_000

C_HEAD_BG = (46, 90, 156)
C_HEAD_FG = (255, 255, 255)
C_ROW_A = (255, 255, 255)
C_ROW_B = (242, 246, 252)
C_BODY_FG = (33, 37, 41)
C_BORDER = (200, 210, 224)
C_FRAME = (150, 175, 205)

_WRAP_MARGIN_RATIO = 0.85


@dataclass(slots=True)
class _CellLayout:
    spec: TableCellSpec
    is_header: bool
    lines: list[str]
    imgs: list[Image.Image] = field(default_factory=list)
    wrapped: list[str] = field(default_factory=list)


@dataclass(frozen=True, slots=True)
class _TableMetrics:
    scale: int
    pad_x: int
    pad_y: int
    line_gap: int
    min_col_w: int
    max_col_w: int
    thumb_h: int
    f_body: FontObject
    f_bold: FontObject
    f_head: FontObject
    probe: ImageDraw.ImageDraw
    char_widths: dict[int, dict[str, float]]


@dataclass(frozen=True, slots=True)
class _TextDrawParams:
    x0: int
    x1: int
    start_y: float
    lines: list[str]
    font: FontObject
    color: tuple[int, int, int]
    align: str


def _font_size_px(font: FontObject) -> int:
    size = getattr(font, "size", BODY_FONT_PX * SS)
    return int(size) if isinstance(size, (int, float)) else BODY_FONT_PX * SS


def _measure_text(metrics: _TableMetrics, text: str, font: FontObject) -> float:
    return float(metrics.probe.textlength(text, font=font))


def _char_width(metrics: _TableMetrics, ch: str, font: FontObject) -> float:
    bucket = metrics.char_widths.setdefault(id(font), {})
    width = bucket.get(ch)
    if width is None:
        width = float(metrics.probe.textlength(ch, font=font))
        bucket[ch] = width
    return width


def _wrap_segment(
    metrics: _TableMetrics,
    seg: str,
    font: FontObject,
    max_w: float,
) -> list[str]:
    if _measure_text(metrics, seg, font) <= max_w:
        return [seg]
    out: list[str] = []
    cur = ""
    est_w = 0.0
    threshold = max_w * _WRAP_MARGIN_RATIO
    for ch in seg:
        ch_w = _char_width(metrics, ch, font)
        if not cur:
            cur = ch
            est_w = ch_w
            continue
        if est_w + ch_w <= threshold:
            cur += ch
            est_w += ch_w
            continue
        exact_w = _measure_text(metrics, cur + ch, font)
        if exact_w > max_w:
            out.append(cur)
            cur = ch
            est_w = ch_w
        else:
            cur += ch
            est_w = exact_w
    if cur:
        out.append(cur)
    return out


def _wrap_lines(
    metrics: _TableMetrics,
    lines: Sequence[str],
    font: FontObject,
    max_w: float,
) -> list[str]:
    out: list[str] = []
    for raw in lines:
        seg = raw.strip()
        if seg:
            out.extend(_wrap_segment(metrics, seg, font, max_w))
    return out or [""]


def _load_thumb(path: str, target_h: int, max_w: int) -> Image.Image | None:
    try:
        with Image.open(path) as raw:
            raw.load()
            if has_transparency(raw):
                im = raw.convert("RGBA")
            elif raw.mode == "RGB":
                im = raw.copy()
            else:
                im = raw.convert("RGB")
    except (OSError, ValueError):
        return None
    ow, oh = im.size
    if ow <= 0 or oh <= 0:
        return None
    th = max(1, int(target_h))
    tw = max(1, round(ow * th / oh))
    if tw > max_w:
        tw, th = max(1, int(max_w)), max(1, round(oh * max(1, int(max_w)) / ow))
    try:
        return im.resize((tw, th), Image.Resampling.LANCZOS)
    except (OSError, ValueError):
        return None


def _build_metrics(resolver: FontResolver | None) -> _TableMetrics:
    faces = resolve_font_faces(resolver)
    reg_p, reg_i = (faces[0].path, faces[0].index) if faces is not None else (None, 0)
    bold_p, bold_i = (faces[1].path, faces[1].index) if faces is not None else (None, 0)
    return _TableMetrics(
        SS,
        CELL_PAD_X * SS,
        ROW_PAD_Y * SS,
        LINE_GAP * SS,
        MIN_COL_W * SS,
        MAX_COL_W * SS,
        THUMB_H * SS,
        load_font(reg_p, BODY_FONT_PX * SS, index=reg_i, resolver=resolver),
        load_font(bold_p, BODY_FONT_PX * SS, index=bold_i, resolver=resolver),
        load_font(bold_p, HEADER_FONT_PX * SS, index=bold_i, resolver=resolver),
        ImageDraw.Draw(Image.new("RGB", (4, 4))),
        {},
    )


def _cell_font(metrics: _TableMetrics, cell: _CellLayout) -> FontObject:
    if cell.is_header:
        return metrics.f_head
    return metrics.f_bold if cell.spec.bold else metrics.f_body


def _prepare_cells(
    table: TableSpec, metrics: _TableMetrics, missing: list[str] | None
) -> list[_CellLayout]:
    layouts: list[_CellLayout] = []
    for spec in table.cells:
        imgs: list[Image.Image] = []
        for path in spec.images:
            thumb = _load_thumb(path, metrics.thumb_h, metrics.max_col_w)
            if thumb is not None:
                imgs.append(thumb)
            elif missing is not None:
                missing.append(path)
        lines = [ln for ln in spec.lines if ln != ""]
        layouts.append(_CellLayout(spec, spec.r < table.header_rows, lines, imgs))
    return layouts


def _cell_natural_width(metrics: _TableMetrics, cell: _CellLayout) -> float:
    width = max((float(im.width) for im in cell.imgs), default=0.0)
    if cell.lines:
        font = _cell_font(metrics, cell)
        text_w = max(
            (_measure_text(metrics, ln, font) for ln in cell.lines), default=0.0
        )
        width = max(width, min(text_w, float(metrics.max_col_w)))
    return width + 2 * metrics.pad_x


def _expand_spanned_cols(
    col_w: list[float],
    cells: list[_CellLayout],
    metrics: _TableMetrics,
) -> None:
    for cell in cells:
        if cell.spec.cs <= 1:
            continue
        need = _cell_natural_width(metrics, cell)
        span = range(cell.spec.c, cell.spec.c + cell.spec.cs)
        have = sum(col_w[c] for c in span)
        if need > have:
            add = (need - have) / cell.spec.cs
            for c in span:
                col_w[c] += add


def _compute_col_layout(
    ncols: int,
    cells: list[_CellLayout],
    metrics: _TableMetrics,
) -> tuple[list[int], list[int]]:
    col_w = [float(metrics.min_col_w)] * ncols
    for cell in cells:
        if cell.spec.cs == 1:
            idx = cell.spec.c
            col_w[idx] = max(col_w[idx], _cell_natural_width(metrics, cell))
    _expand_spanned_cols(col_w, cells, metrics)
    rounded = scale_columns_to_max(
        [round(w) for w in col_w],
        metrics.min_col_w,
        MAX_TABLE_W * metrics.scale,
    )
    col_x = [0]
    for w in rounded:
        col_x.append(col_x[-1] + w)
    return rounded, col_x


def _fit_images_and_wrap(
    cells: list[_CellLayout],
    col_w: list[int],
    metrics: _TableMetrics,
) -> None:
    for cell in cells:
        span_w = sum(col_w[cell.spec.c : cell.spec.c + cell.spec.cs])
        inner_w = span_w - 2 * metrics.pad_x
        fitted: list[Image.Image] = []
        for im in cell.imgs:
            if im.width > inner_w:
                fit_w = max(1, int(inner_w))
                fit_h = max(1, round(im.height * fit_w / im.width))
                im = im.resize((fit_w, fit_h), Image.Resampling.LANCZOS)
            fitted.append(im)
        cell.imgs = fitted
        if cell.lines:
            font = _cell_font(metrics, cell)
            cell.wrapped = _wrap_lines(
                metrics, cell.lines, font, float(max(inner_w, 1))
            )


def _img_block_h(cell: _CellLayout, line_gap: int) -> int:
    if not cell.imgs:
        return 0
    return sum(im.height for im in cell.imgs) + (len(cell.imgs) - 1) * line_gap


def _text_block_h(metrics: _TableMetrics, cell: _CellLayout) -> int:
    count = len(cell.wrapped)
    if count == 0:
        return 0
    return (
        count * _font_size_px(_cell_font(metrics, cell))
        + (count - 1) * metrics.line_gap
    )


def _cell_content_h(metrics: _TableMetrics, cell: _CellLayout) -> int:
    ih = _img_block_h(cell, metrics.line_gap)
    th = _text_block_h(metrics, cell)
    gap = metrics.line_gap if (ih and th) else 0
    return ih + gap + th + 2 * metrics.pad_y


def _compute_row_y(
    nrows: int,
    cells: list[_CellLayout],
    metrics: _TableMetrics,
) -> list[int]:
    row_h = [BODY_FONT_PX * metrics.scale + 2 * metrics.pad_y] * nrows
    for cell in cells:
        if cell.spec.rs == 1:
            row_h[cell.spec.r] = max(row_h[cell.spec.r], _cell_content_h(metrics, cell))
    for cell in cells:
        if cell.spec.rs <= 1:
            continue
        span = range(cell.spec.r, cell.spec.r + cell.spec.rs)
        have = sum(row_h[r] for r in span)
        need = _cell_content_h(metrics, cell)
        if need > have:
            add = round((need - have) / cell.spec.rs)
            for r in span:
                row_h[r] += add
    row_y = [0]
    for h in row_h:
        row_y.append(row_y[-1] + h)
    return row_y


def _resolve_align(cell: _CellLayout) -> str:
    if cell.spec.align in ("l", "c", "r"):
        return str(cell.spec.align)
    if cell.is_header:
        return "c"
    return "l" if len(cell.wrapped) > 1 else "c"


def _draw_text_lines(
    draw: ImageDraw.ImageDraw,
    metrics: _TableMetrics,
    params: _TextDrawParams,
) -> None:
    line_step = _font_size_px(params.font) + metrics.line_gap
    ty = params.start_y
    for ln in params.lines:
        if params.align == "l":
            tx = float(params.x0 + metrics.pad_x)
        else:
            lw = _measure_text(metrics, ln, params.font)
            if params.align == "r":
                tx = params.x1 - metrics.pad_x - lw
            else:
                tx = params.x0 + (params.x1 - params.x0 - lw) / 2
        draw.text((tx, ty), ln, font=params.font, fill=params.color)
        ty += line_step


def _draw_one_cell(
    img: Image.Image,
    draw: ImageDraw.ImageDraw,
    cell: _CellLayout,
    bounds: tuple[int, int, int, int],
    metrics: _TableMetrics,
) -> None:
    x0, x1, y0, y1 = bounds
    ih = _img_block_h(cell, metrics.line_gap)
    th = _text_block_h(metrics, cell)
    gap = metrics.line_gap if (ih and th) else 0
    cy = y0 + (y1 - y0 - (ih + gap + th)) / 2
    for im in cell.imgs:
        ix = int(x0 + (x1 - x0 - im.width) / 2)
        img.paste(im, (ix, int(cy)), im if im.mode == "RGBA" else None)
        cy += im.height + metrics.line_gap
    if cell.wrapped:
        fg = C_HEAD_FG if cell.is_header else C_BODY_FG
        params = _TextDrawParams(
            x0,
            x1,
            cy,
            cell.wrapped,
            _cell_font(metrics, cell),
            fg,
            _resolve_align(cell),
        )
        _draw_text_lines(draw, metrics, params)


def _draw_cells(
    img: Image.Image,
    draw: ImageDraw.ImageDraw,
    table: TableSpec,
    cells: list[_CellLayout],
    grid: tuple[list[int], list[int], _TableMetrics],
) -> None:
    col_x, row_y, metrics = grid
    for cell in cells:
        x0, x1 = col_x[cell.spec.c], col_x[cell.spec.c + cell.spec.cs]
        y0, y1 = row_y[cell.spec.r], row_y[cell.spec.r + cell.spec.rs]
        bg = (
            C_HEAD_BG
            if cell.is_header
            else (C_ROW_A if (cell.spec.r - table.header_rows) % 2 == 0 else C_ROW_B)
        )
        draw.rectangle([x0, y0, x1, y1], fill=bg)
        _draw_one_cell(img, draw, cell, (x0, x1, y0, y1), metrics)


def _draw_borders(
    draw: ImageDraw.ImageDraw,
    table: TableSpec,
    cells: list[_CellLayout],
    col_x: list[int],
    row_y: list[int],
) -> None:
    bw, total_w, total_h = max(1, SS // 2), col_x[-1], row_y[-1]
    for cell in cells:
        x0, x1 = col_x[cell.spec.c], col_x[cell.spec.c + cell.spec.cs]
        y0, y1 = row_y[cell.spec.r], row_y[cell.spec.r + cell.spec.rs]
        if SHOW_VGRID:
            draw.rectangle([x0, y0, x1 - 1, y1 - 1], outline=C_BORDER, width=bw)
        else:
            draw.line([x0, y0, x1, y0], fill=C_BORDER, width=bw)
            draw.line([x0, y1 - 1, x1, y1 - 1], fill=C_BORDER, width=bw)
    if 0 < table.header_rows < table.nrows:
        hy = row_y[table.header_rows]
        draw.line([0, hy, total_w, hy], fill=C_FRAME, width=bw)
    if SHOW_VGRID:
        draw.rectangle([0, 0, total_w - 1, total_h - 1], outline=C_FRAME, width=bw)
    else:
        draw.line([0, 0, total_w, 0], fill=C_FRAME, width=bw)
        draw.line([0, total_h - 1, total_w, total_h - 1], fill=C_FRAME, width=bw)


def render_table(
    spec: TableSpec | Mapping[str, object],
    out_path: Path | str,
    *,
    missing: list[str] | None = None,
    resolver: FontResolver | None = None,
) -> tuple[Path, tuple[int, int]]:
    """Render a generic grid `spec` to a PNG at `out_path` and return `(Path, (w, h))`.

    Records unreadable cell thumbnail paths into `missing` when provided.
    Raises `ValueError` for empty specs or pixel counts exceeding `MAX_TABLE_PX`.
    """
    table = normalize_table_spec(spec)
    metrics = _build_metrics(resolver)
    cells = _prepare_cells(table, metrics, missing)
    col_w, col_x = _compute_col_layout(table.ncols, cells, metrics)
    _fit_images_and_wrap(cells, col_w, metrics)
    row_y = _compute_row_y(table.nrows, cells, metrics)
    total_w, total_h = col_x[-1], row_y[-1]
    if total_w * total_h > MAX_TABLE_PX:
        raise ValueError(f"table too large to render: {total_w}x{total_h}px")
    img = Image.new("RGB", (total_w, total_h), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    _draw_cells(img, draw, table, cells, (col_x, row_y, metrics))
    _draw_borders(draw, table, cells, col_x, row_y)
    if SS != 1:
        resized = (max(1, total_w // SS), max(1, total_h // SS))
        img = img.resize(resized, Image.Resampling.LANCZOS)
    dest = Path(out_path)
    img.save(dest, "PNG")
    return dest, img.size


def _render_one_request(
    req: TableRenderRequest,
    resolver: FontResolver | None,
) -> TableRenderResult | Exception:
    missing: list[str] = []
    try:
        path, size = render_table(
            req.spec, req.out_path, missing=missing, resolver=resolver
        )
        return TableRenderResult(path, size, tuple(missing))
    except Exception as exc:  # noqa: BLE001 - per-table batch isolation boundary
        return exc


def render_tables_parallel(
    items: Sequence[TableRenderRequest],
    *,
    max_workers: int = 4,
    resolver: FontResolver | None = None,
) -> list[TableRenderResult | Exception]:
    """Render multiple table images across a bounded thread pool, preserving input order.

    Per-table errors are returned inline as `Exception` values so one failed table
    never aborts sibling tables.
    """
    if not items:
        return []
    if len(items) == 1 or max_workers <= 1:
        return [_render_one_request(item, resolver) for item in items]
    workers = min(max_workers, len(items))
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = [pool.submit(_render_one_request, item, resolver) for item in items]
        return [future.result() for future in futures]
