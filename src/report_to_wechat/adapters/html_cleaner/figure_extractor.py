"""Decomposed figure-table extraction (replacing CC=81 legacy extractor) and rendering."""

from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path

from bs4 import Tag

from report_to_wechat.adapters.html_cleaner.asset_inliner import register_asset
from report_to_wechat.adapters.html_cleaner.inline_renderer import (
    build_block_img_tag,
    cleanup_inline_html,
    collect_block_images_html,
    render_figure_caption_html,
    render_figure_images_html,
    render_figure_source_html,
    render_inline_children,
)
from report_to_wechat.adapters.html_cleaner.models import (
    CleanerContext,
    FigureSegment,
    cfg_bool,
    tag_attr_str,
    tag_has_image,
)
from report_to_wechat.adapters.html_cleaner.table_spec import (
    grid_rows_to_spec,
    has_chart_like_image,
    looks_dense_grid,
    row_direct_cells,
    table_direct_rows,
)
from report_to_wechat.adapters.image_render import render_table
from report_to_wechat.domain.wechat_style import normalize_text

CellRange = tuple[int, int, Tag]
InlineSpan = tuple[int, int, str]


@dataclass(slots=True)
class _GroupRows:
    cap_row: list[Tag]
    img_rows: list[list[Tag]]
    note_rows: list[list[Tag]]
    src_rows: list[list[Tag]]


def _cell_text(cell: Tag | None) -> str:
    return normalize_text(cell.get_text(" ", strip=True)) if cell is not None else ""


def _parse_colspan(cell: Tag) -> int:
    try:
        return max(1, int((tag_attr_str(cell, "colspan") or "1").strip()))
    except ValueError:
        return 1


def table_rows_expanded(table: Tag, *, direct_only: bool = False) -> list[list[Tag]]:
    """Expand each `<tr>` into colspan-repeated cell references."""
    trs = table_direct_rows(table) if direct_only else list(table.find_all("tr"))
    rows: list[list[Tag]] = []
    for tr in trs:
        row_cells: list[Tag] = []
        for cell in row_direct_cells(tr):
            row_cells.extend([cell] * _parse_colspan(cell))
        if row_cells:
            rows.append(row_cells)
    return rows


def _unwrap_single_cell_wrapper(table: Tag) -> Tag:
    current = table
    while True:
        direct = table_direct_rows(current)
        if len(direct) != 1:
            return current
        cells = row_direct_cells(direct[0])
        if len(cells) != 1:
            return current
        inner = cells[0].find("table")
        if not isinstance(inner, Tag):
            return current
        current = inner


def _cell_pasted_grid_table(cell: Tag | None) -> Tag | None:
    if cell is None or tag_has_image(cell):
        return None
    nested = cell.find("table")
    if not isinstance(nested, Tag):
        return None
    nested_rows = table_direct_rows(nested)
    if len(nested_rows) < 2:
        return None
    if not any(len(row_direct_cells(tr)) >= 2 for tr in nested_rows):
        return None
    return nested


def _ensure_pasted_table_png(
    ctx: CleanerContext,
    nested: Tag,
    *,
    caption_label: str = "",
) -> str | None:
    key = id(nested)
    if key in ctx.pasted_table_pngs:
        return ctx.pasted_table_pngs[key] or None
    png_path = ""
    if ctx.generated_dir:
        png_path = _render_pasted_table_to_dir(
            ctx, nested, len(ctx.pasted_table_pngs), caption_label=caption_label
        )
    ctx.pasted_table_pngs[key] = png_path
    return png_path or None


def _record_pasted_failure(
    ctx: CleanerContext,
    detail: str,
    error: str,
    caption_label: str,
) -> None:
    if ctx.current_block is not None:
        ctx.note_failed(
            ctx.current_block, detail, error, caption_override=caption_label
        )
    else:
        ctx.note_render_problem(f"{detail}：{error}")


def _render_pasted_table_to_dir(
    ctx: CleanerContext,
    nested: Tag,
    seq: int,
    *,
    caption_label: str = "",
) -> str:
    try:
        spec = grid_rows_to_spec(ctx, table_direct_rows(nested), set())
        if spec is None:
            ctx.on_log("  -> figure-frame pasted table skipped: unrenderable grid")
            _record_pasted_failure(
                ctx,
                "图框内贴入的表格无法渲染（网格不可解析）",
                "unrenderable grid",
                caption_label,
            )
            return ""
        assert ctx.generated_dir is not None  # noqa: S101 - caller checks
        out_png = ctx.generated_dir / f"figure_pasted_table_{seq}.png"
        missing: list[str] = []
        render_table(spec, out_png, missing=missing)
        ctx.opaque_generated_paths.add(out_png.resolve())
        ctx.on_log(
            f"  -> figure-frame pasted table image: {spec.nrows} rows x {spec.ncols} cols"
        )
        if missing:
            _record_pasted_failure(
                ctx,
                f"图框内贴入的表格中有 {len(missing)} 张单元格图片未能读取（表图中该格留空）",
                "image unreadable",
                caption_label,
            )
        return str(out_png)
    except Exception as exc:  # noqa: BLE001 - pasted table fail-soft
        ctx.on_log(f"  -> figure-frame pasted table skipped: {exc}")
        _record_pasted_failure(
            ctx,
            "图框内贴入的表格未能转成图片（该处留空）",
            f"{type(exc).__name__}: {exc}",
            caption_label,
        )
        return ""


def _pasted_table_img_html(
    ctx: CleanerContext,
    png: str,
) -> str:
    resolved = register_asset(ctx, Path(png).as_uri(), inline=True)
    return build_block_img_tag(ctx.out_cfg, resolved) if resolved else ""


def _unique_cell_ranges(row: Sequence[Tag]) -> list[CellRange]:
    ranges: list[CellRange] = []
    seen: set[int] = set()
    for col, cell in enumerate(row):
        key = id(cell)
        if key in seen:
            continue
        seen.add(key)
        end = col + 1
        while end < len(row) and row[end] is cell:
            end += 1
        ranges.append((col, end, cell))
    return ranges


def _group_columns_by_span(
    max_cols: int,
    all_ranges: Sequence[CellRange],
    img_ranges: Sequence[CellRange],
) -> list[list[int]]:
    parent = list(range(max_cols))

    def find(col: int) -> int:
        while parent[col] != col:
            parent[col] = parent[parent[col]]
            col = parent[col]
        return col

    for start, end, _ in all_ranges:
        root_start = find(start)
        for col in range(start + 1, end):
            root_col = find(col)
            if root_start != root_col:
                parent[root_col] = root_start

    groups: dict[int, list[int]] = {}
    for col in range(max_cols):
        if any(start <= col < end for start, end, _ in img_ranges):
            groups.setdefault(find(col), []).append(col)
    return sorted(groups.values(), key=min)


def _overlapping(ranges: Sequence[CellRange], cols: Sequence[int]) -> list[CellRange]:
    left, right = min(cols), max(cols) + 1
    return [(s, e, cell) for s, e, cell in ranges if s < right and e > left]


def _caption_for_img_cell(
    ctx: CleanerContext,
    caps: Sequence[CellRange],
    img_range: CellRange,
    idx: int,
    total: int,
) -> str:
    i_start, i_end, _ = img_range
    overlapping = [
        cap_cell
        for c_start, c_end, cap_cell in caps
        if c_start < i_end and c_end > i_start
    ]
    if len(overlapping) == 1:
        return ctx.caption_label(_cell_text(overlapping[0]))
    if len(caps) == total:
        return ctx.caption_label(_cell_text(caps[idx][2]))
    return ""


def _render_pasted_slot(
    ctx: CleanerContext,
    nested: Tag,
    col_caption: str,
) -> str:
    png = _ensure_pasted_table_png(ctx, nested, caption_label=col_caption)
    return _pasted_table_img_html(ctx, png) if png else ""


def _collect_group_images(
    ctx: CleanerContext,
    imgs: Sequence[CellRange],
    caps: Sequence[CellRange],
) -> list[str]:
    images_html: list[str] = []
    for idx, img_range in enumerate(imgs):
        cell = img_range[2]
        cell_web = collect_block_images_html(ctx, cell)
        if cell_web:
            images_html.extend(cell_web)
            continue
        nested = _cell_pasted_grid_table(cell)
        if nested is None:
            continue
        col_caption = _caption_for_img_cell(ctx, caps, img_range, idx, len(imgs))
        # Keep an empty slot on pasted-table failure so sibling columns stay aligned.
        images_html.append(_render_pasted_slot(ctx, nested, col_caption))
    return images_html


def _assign_paired_notes(
    count: int,
    note_html: Sequence[InlineSpan],
) -> list[str]:
    note_for = [""] * count
    if len(note_html) == count:
        return [item[2] for item in note_html]
    if note_html:
        note_for[-1] = cleanup_inline_html(
            "<br/>".join(item[2] for item in note_html if item[2])
        )
    return note_for


def _assign_paired_sources(
    cap_html: Sequence[InlineSpan],
    src_html: Sequence[InlineSpan],
) -> list[str]:
    count = len(cap_html)
    src_for = [""] * count
    if len(src_html) == count:
        return [item[2] for item in src_html]
    if len(src_html) == 1:
        s_start, s_end, s_inline = src_html[0]
        covered = [
            idx
            for idx, (c_start, c_end, _) in enumerate(cap_html)
            if c_start < s_end and c_end > s_start
        ]
        target = covered[0] if len(covered) == 1 else count - 1
        src_for[target] = s_inline
    return src_for


def _can_pair_column_items(
    cap_html: Sequence[InlineSpan],
    src_html: Sequence[InlineSpan],
    images_html: Sequence[str],
) -> bool:
    image_count = len(images_html)
    return (
        image_count > 1
        and len(cap_html) == image_count
        and len(src_html) in {0, 1, image_count}
    )


def _join_spans_html(spans: Sequence[InlineSpan]) -> str:
    return cleanup_inline_html("<br/>".join(item[2] for item in spans if item[2]))


def _build_paired_segments(
    cap_html: Sequence[InlineSpan],
    note_html: Sequence[InlineSpan],
    src_html: Sequence[InlineSpan],
    images_html: Sequence[str],
) -> list[FigureSegment]:
    note_for = _assign_paired_notes(len(cap_html), note_html)
    src_for = _assign_paired_sources(cap_html, src_html)
    return [
        FigureSegment(
            caption_html=cap_html[idx][2],
            images_html=[images_html[idx]] if images_html[idx] else [],
            source_html=cleanup_inline_html(
                "<br/>".join(v for v in (note_for[idx], src_for[idx]) if v)
            ),
        )
        for idx in range(len(cap_html))
    ]


def _build_column_group_segments(
    cap_html: Sequence[InlineSpan],
    note_html: Sequence[InlineSpan],
    src_html: Sequence[InlineSpan],
    images_html: Sequence[str],
) -> list[FigureSegment]:
    if not images_html or not cap_html:
        return []
    if _can_pair_column_items(cap_html, src_html, images_html):
        return _build_paired_segments(cap_html, note_html, src_html, images_html)
    return [
        FigureSegment(
            caption_html=_join_spans_html(cap_html),
            images_html=[img for img in images_html if img],
            source_html=_join_spans_html([*note_html, *src_html]),
        )
    ]


def _render_spans_inline(
    ctx: CleanerContext,
    ranges: Sequence[CellRange],
    *,
    preserve_color: bool,
) -> list[InlineSpan]:
    return [
        (
            start,
            end,
            cleanup_inline_html(
                render_inline_children(ctx, cell, preserve_color=preserve_color)
            ),
        )
        for start, end, cell in ranges
    ]


def _filter_rows_ranges(
    rows: Sequence[Sequence[Tag]],
    predicate: Callable[[Tag], bool],
) -> list[CellRange]:
    matches: list[CellRange] = []
    for row in rows:
        for item in _unique_cell_ranges(row):
            if predicate(item[2]):
                matches.append(item)
    return matches


def _collect_group_ranges(
    ctx: CleanerContext,
    group_rows: _GroupRows,
    *,
    has_real_image: bool,
) -> tuple[list[CellRange], list[CellRange], list[CellRange], list[CellRange]]:
    cap_ranges = _filter_rows_ranges(
        [group_rows.cap_row], lambda c: bool(ctx.regexes.caption.search(_cell_text(c)))
    )
    img_ranges = _filter_rows_ranges(
        group_rows.img_rows, lambda c: _is_figure_cell(c, has_real_image=has_real_image)
    )
    note_ranges = _filter_rows_ranges(
        group_rows.note_rows, lambda c: bool(_cell_text(c))
    )
    src_ranges = _filter_rows_ranges(
        group_rows.src_rows, lambda c: bool(ctx.regexes.source.search(_cell_text(c)))
    )
    return cap_ranges, img_ranges, note_ranges, src_ranges


def _extract_group_segments(
    ctx: CleanerContext,
    group_rows: _GroupRows,
    *,
    has_real_image: bool,
) -> list[FigureSegment]:
    all_rows = [
        group_rows.cap_row,
        *group_rows.img_rows,
        *group_rows.note_rows,
        *group_rows.src_rows,
    ]
    max_cols = max(len(row) for row in all_rows)
    cap_ranges, img_ranges, note_ranges, src_ranges = _collect_group_ranges(
        ctx, group_rows, has_real_image=has_real_image
    )
    col_groups = _group_columns_by_span(
        max_cols, [*cap_ranges, *img_ranges, *note_ranges, *src_ranges], img_ranges
    )
    segments: list[FigureSegment] = []
    for cols in col_groups:
        caps = _overlapping(cap_ranges, cols)
        if not caps:
            continue
        imgs = _overlapping(img_ranges, cols)
        notes = _overlapping(note_ranges, cols)
        sources = _overlapping(src_ranges, cols)
        segments.extend(
            _build_column_group_segments(
                _render_spans_inline(ctx, caps, preserve_color=True),
                _render_spans_inline(ctx, notes, preserve_color=False),
                _render_spans_inline(ctx, sources, preserve_color=False),
                _collect_group_images(ctx, imgs, caps),
            )
        )
    return segments


def _is_figure_cell(cell: Tag, *, has_real_image: bool) -> bool:
    if tag_has_image(cell):
        return True
    return has_real_image and _cell_pasted_grid_table(cell) is not None


def _row_has_figure(row: Sequence[Tag], *, has_real_image: bool) -> bool:
    return any(_is_figure_cell(c, has_real_image=has_real_image) for c in row)


def _row_has_source(ctx: CleanerContext, row: Sequence[Tag]) -> bool:
    return any(ctx.regexes.source.search(_cell_text(c)) for c in row)


def _row_has_caption(ctx: CleanerContext, row: Sequence[Tag]) -> bool:
    return any(ctx.regexes.caption.search(_cell_text(c)) for c in row)


def _row_has_text(row: Sequence[Tag]) -> bool:
    return any(_cell_text(c) for c in row)


def _slice_figure_group(
    ctx: CleanerContext,
    rows: Sequence[list[Tag]],
    cap_idx: int,
    next_cap: int,
    *,
    has_real_image: bool,
) -> _GroupRows | None:
    candidates = rows[cap_idx + 1 : next_cap]
    img_rows = [
        row for row in candidates if _row_has_figure(row, has_real_image=has_real_image)
    ]
    if not img_rows:
        return None
    src_rows = [row for row in candidates if _row_has_source(ctx, row)]
    excluded = {id(row) for row in (*img_rows, *src_rows)}
    note_rows = [
        row for row in candidates if id(row) not in excluded and _row_has_text(row)
    ]
    return _GroupRows(
        cap_row=rows[cap_idx],
        img_rows=img_rows,
        note_rows=note_rows,
        src_rows=src_rows,
    )


def _is_mixed_frame(groups: Sequence[_GroupRows]) -> bool:
    if len(groups) < 2:
        return False
    cells = [cell for group in groups for row in group.img_rows for cell in row]
    return any(
        tag_has_image(cell) and not _cell_text(cell) and not cell.find("table")
        for cell in cells
    ) and any(_cell_pasted_grid_table(cell) is not None for cell in cells)


def _figure_groups(
    ctx: CleanerContext, rows: Sequence[list[Tag]], *, has_real_image: bool
) -> list[_GroupRows]:
    cap_indices = [i for i, row in enumerate(rows) if _row_has_caption(ctx, row)]
    groups: list[_GroupRows] = []
    for gi, cap_idx in enumerate(cap_indices):
        next_cap = cap_indices[gi + 1] if gi + 1 < len(cap_indices) else len(rows)
        group_rows = _slice_figure_group(
            ctx, rows, cap_idx, next_cap, has_real_image=has_real_image
        )
        if group_rows is not None:
            groups.append(group_rows)
    return groups


def extract_figure_segments_from_table(
    ctx: CleanerContext,
    table: Tag,
) -> list[FigureSegment]:
    """Select a Word figure layout before rendering or registering its images."""
    unwrapped = _unwrap_single_cell_wrapper(table)
    rows = table_rows_expanded(unwrapped, direct_only=True)
    has_real_image = tag_has_image(unwrapped)
    groups = _figure_groups(ctx, rows, has_real_image=has_real_image)
    if not groups:
        return []
    if not _is_mixed_frame(groups) and not has_chart_like_image(table):
        if looks_dense_grid(table, ctx.regexes.caption, ctx.regexes.source):
            return []
    segments: list[FigureSegment] = []
    for group in groups:
        segments.extend(
            _extract_group_segments(ctx, group, has_real_image=has_real_image)
        )
    return segments


def render_figure_segment(
    ctx: CleanerContext,
    segment: FigureSegment,
) -> str:
    """Render one `FigureSegment` into caption + centered images + source HTML."""
    if not cfg_bool(ctx.out_cfg, "generate_images", default=True):
        return ""
    parts: list[str] = []
    if segment.caption_html.strip():
        parts.append(render_figure_caption_html(ctx.out_cfg, segment.caption_html))
    if segment.images_html:
        parts.append(render_figure_images_html(ctx.out_cfg, segment.images_html))
    if segment.source_html.strip():
        parts.append(render_figure_source_html(ctx.out_cfg, segment.source_html))
    return "\n".join(parts)
