"""Data table rendering, parallel batch PNG generation, fallback text, and valuation tables."""

from __future__ import annotations

import copy
import html
import re
from collections.abc import Sequence
from pathlib import Path

from bs4 import BeautifulSoup, Tag

from report_to_wechat.adapters.html_cleaner.asset_inliner import register_asset
from report_to_wechat.adapters.html_cleaner.inline_renderer import (
    build_block_img_tag,
    cleanup_inline_html,
    render_body_paragraph_html,
    render_figure_caption_html,
    render_figure_images_html,
    render_figure_source_html,
    render_inline_children,
    strip_leading_inline_breaks,
)
from report_to_wechat.adapters.html_cleaner.models import (
    Block,
    CleanerContext,
    cfg_bool,
    cfg_num_css,
    cfg_str,
)
from report_to_wechat.adapters.html_cleaner.table_spec import (
    build_table_spec,
    cell_own_text,
    meta_inline_from_row,
    row_direct_cells,
    table_direct_rows,
)
from report_to_wechat.adapters.image_render import (
    TableCellSpec,
    TableRenderRequest,
    TableRenderResult,
    TableSpec,
    content_signature,
    render_table,
    render_tables_parallel,
    render_valuation_from_docx,
)
from report_to_wechat.app.ports import ConversionError
from report_to_wechat.domain.wechat_style import WECHAT_FONT_FAMILY, normalize_text

_TABLE_BOOKMARK_RE = re.compile(r"\[Table_\w+\]")


def _record_table_render_outcome(
    ctx: CleanerContext,
    block: Block,
    spec: TableSpec,
    outcome: TableRenderResult | Exception,
) -> None:
    ctx.current_block_idx = block.idx
    ctx.current_block = block
    if isinstance(outcome, Exception):
        ctx.on_log(f"  -> data table skipped (block {block.idx}): {outcome}")
        ctx.note_render_problem(f"表图渲染失败（block {block.idx}）：{outcome}")
        block.table_png_path = ""
        return
    block.table_png_path = str(outcome.out_path)
    ctx.opaque_generated_paths.add(outcome.out_path.resolve())
    ctx.on_log(
        f"  -> data table image: {spec.nrows} rows x {spec.ncols} cols (block {block.idx})"
    )
    if outcome.missing_images:
        ctx.note_failed(
            block,
            f"中有 {len(outcome.missing_images)} 张单元格图片未能读取（表图中该格留空）",
            "image unreadable",
        )


def _pending_data_table_targets(
    ctx: CleanerContext,
    blocks: Sequence[Block],
) -> list[tuple[Block, TableSpec, TableRenderRequest]]:
    assert ctx.generated_dir is not None  # noqa: S101 - caller checks
    targets: list[tuple[Block, TableSpec, TableRenderRequest]] = []
    for block in blocks:
        if block.drop or block.role != "data_table" or block.table_png_path is not None:
            continue
        spec = block.table_build.spec if block.table_build is not None else None
        if spec is None:
            continue
        out_png = ctx.generated_dir / f"data_table_{block.idx}.png"
        targets.append((block, spec, TableRenderRequest(spec, out_png)))
    return targets


def prerender_data_tables_parallel(
    ctx: CleanerContext,
    blocks: Sequence[Block],
) -> None:
    """Render >= 2 data tables concurrently via `render_tables_parallel`, preserving order."""
    if not ctx.generated_dir or not cfg_bool(
        ctx.out_cfg, "generate_images", default=True
    ):
        return
    targets = _pending_data_table_targets(ctx, blocks)
    if len(targets) < 2:
        return
    outcomes = render_tables_parallel([req for _, _, req in targets], max_workers=4)
    for (block, spec, _), outcome in zip(targets, outcomes, strict=True):
        _record_table_render_outcome(ctx, block, spec, outcome)


def ensure_table_png(
    ctx: CleanerContext,
    block: Block,
    spec: TableSpec | None,
) -> str | None:
    """Render one data table to PNG (cached on `block.table_png_path`)."""
    if block.table_png_path is not None:
        return block.table_png_path or None
    if spec is None or not ctx.generated_dir:
        block.table_png_path = ""
        return None
    out_png = ctx.generated_dir / f"data_table_{block.idx}.png"
    missing: list[str] = []
    try:
        path, size = render_table(spec, out_png, missing=missing)
        _record_table_render_outcome(
            ctx, block, spec, TableRenderResult(path, size, tuple(missing))
        )
        return str(path)
    except Exception as exc:  # noqa: BLE001 - table render fail-soft fallback
        _record_table_render_outcome(ctx, block, spec, exc)
        return None


def render_spec_as_text(ctx: CleanerContext, spec: TableSpec | None) -> str:
    """Fallback rendering of a text-only `TableSpec` into pipe-delimited paragraphs."""
    if spec is None:
        return ""
    by_row: dict[int, list[TableCellSpec]] = {}
    for cell in spec.cells:
        by_row.setdefault(cell.r, []).append(cell)
    paras: list[str] = []
    for r in sorted(by_row):
        pieces = [
            " ".join(cell.lines)
            for cell in sorted(by_row[r], key=lambda item: item.c)
            if cell.lines
        ]
        txt = " | ".join(pieces)
        if txt.strip(" |"):
            paras.append(render_body_paragraph_html(ctx.out_cfg, html.escape(txt)))
    return "\n".join(paras)


def _spec_has_images(spec: TableSpec) -> bool:
    return any(cell.images for cell in spec.cells)


def _render_table_body_part(
    ctx: CleanerContext,
    block: Block,
    spec: TableSpec | None,
) -> str:
    png = ensure_table_png(ctx, block, spec)
    if png:
        try:
            resolved = register_asset(ctx, Path(png).as_uri(), inline=True)
        except PermissionError as exc:
            if spec is None or _spec_has_images(spec):
                raise
            ctx.on_log(f"  [warn] table image unreadable, kept as text: {exc}")
            return render_spec_as_text(ctx, spec)
        if resolved:
            return render_figure_images_html(
                ctx.out_cfg, [build_block_img_tag(ctx.out_cfg, resolved)]
            )
        return ""
    if spec is None:
        return ""
    if _spec_has_images(spec):
        raise ConversionError("含图片的表格未能转成图片")
    return render_spec_as_text(ctx, spec)


def render_data_table_block(
    ctx: CleanerContext,
    block: Block,
) -> str:
    """Render a `data_table` block (caption + table PNG or text fallback + source)."""
    if not cfg_bool(ctx.out_cfg, "generate_images", default=True):
        return ""
    built = block.table_build
    spec = built.spec if built is not None else None
    parts: list[str] = []
    if built is not None and built.caption_html:
        parts.append(render_figure_caption_html(ctx.out_cfg, built.caption_html))
    body_part = _render_table_body_part(ctx, block, spec)
    if body_part:
        parts.append(body_part)
    if built is not None and built.source_html:
        parts.append(render_figure_source_html(ctx.out_cfg, built.source_html))
    return "\n".join(p for p in parts if p)


def render_leftover_table_text(ctx: CleanerContext, table: Tag) -> str:
    """Preserve single-cell title tables (e.g. `XX三大财务预测表`) as body paragraphs."""
    content_cells = [
        cell
        for tr in table_direct_rows(table)
        for cell in row_direct_cells(tr)
        if normalize_text(cell.get_text(" ", strip=True))
    ]
    if len(content_cells) != 1:
        return ""
    clone = copy.copy(content_cells[0])
    for nested in clone.find_all("table"):
        nested.decompose()
    inner = cleanup_inline_html(render_inline_children(ctx, clone))
    if not inner:
        return ""
    plain = normalize_text(
        BeautifulSoup(inner, "html.parser").get_text(" ", strip=True)
    )
    if not plain or _TABLE_BOOKMARK_RE.fullmatch(plain):
        return ""
    out = ctx.out_cfg
    return (
        f'<p style="margin:{cfg_str(out, "paragraph_margin_top_css", "0")} '
        f"{cfg_str(out, 'paragraph_margin_right_css', '0')} "
        f"{cfg_num_css(out, 'paragraph_margin_bottom_em', 0.85)}em "
        f"{cfg_str(out, 'paragraph_margin_left_css', '0')}; "
        f"text-indent:{cfg_str(out, 'table_fallback_text_indent_css', '0')}; "
        f"text-align:{cfg_str(out, 'paragraph_text_align', 'left')}; "
        f"font-family:{cfg_str(out, 'font_family', WECHAT_FONT_FAMILY)}; "
        f"font-size:{cfg_num_css(out, 'font_size_px', 14)}px; "
        f'line-height:{cfg_num_css(out, "line_height", 1.75)};">{inner}</p>'
    )


def table_to_text(ctx: CleanerContext, table: Tag) -> str:
    """Convert a generic table into pipe-separated body paragraphs."""
    paragraphs: list[str] = []
    for tr in table.find_all("tr"):
        cells = [
            html.escape(normalize_text(cell.get_text(" ", strip=True)))
            for cell in row_direct_cells(tr)
            if normalize_text(cell.get_text(" ", strip=True))
        ]
        if cells:
            paragraphs.append(
                render_body_paragraph_html(ctx.out_cfg, " | ".join(cells))
            )
    return "\n".join(paragraphs)


def is_valuation_table(ctx: CleanerContext, table: Tag) -> bool:
    """Return True if the first 3 rows of `table` contain the configured valuation keyword."""
    keyword = cfg_str(ctx.doc_cfg, "valuation_table_keyword", "估值表")
    rows = list(table.find_all("tr"))
    for tr in rows[:3]:
        for cell in row_direct_cells(tr):
            if keyword in normalize_text(cell.get_text(" ", strip=True)):
                return True
    return False


def _ensure_valuation_png(ctx: CleanerContext, block: Block) -> str | None:
    if ctx.valuation_cache is not None:
        cached = ctx.valuation_cache.get("png")
        return str(cached) if cached else None
    ctx.valuation_cache = {}
    if ctx.source_docx_path is None or ctx.generated_dir is None:
        return None
    keyword = cfg_str(ctx.doc_cfg, "valuation_table_keyword", "估值表")
    html_rows = [
        [cell_own_text(cell) for cell in row_direct_cells(tr)]
        for tr in table_direct_rows(block.tag)
    ]
    signature = content_signature(html_rows)
    out_png = ctx.generated_dir / "valuation_table.png"
    try:
        rendered = render_valuation_from_docx(
            ctx.source_docx_path,
            out_png,
            keyword=keyword,
            signature=signature,
            notes_re=ctx.regexes.source,
        )
    except Exception as exc:  # noqa: BLE001 - fallback to generic data table
        ctx.on_log(
            f"  [warn] 估值表未能按专用样式转图，将改用普通表格处理："
            f"{type(exc).__name__}: {exc}"
        )
        return None
    if rendered is None:
        return None
    png_path, _size, _notes = rendered
    ctx.opaque_generated_paths.add(png_path.resolve())
    ctx.valuation_cache = {"png": str(png_path)}
    ctx.on_log("  -> valuation table image rendered")
    return str(png_path)


def _find_valuation_meta_rows(
    ctx: CleanerContext,
    table: Tag,
) -> tuple[Tag | None, list[Tag]]:
    keyword = cfg_str(ctx.doc_cfg, "valuation_table_keyword", "估值表")
    cap_row: Tag | None = None
    src_rows: list[Tag] = []
    for tr in table.find_all("tr"):
        texts = [
            normalize_text(c.get_text(" ", strip=True)) for c in row_direct_cells(tr)
        ]
        if cap_row is None and any(
            ctx.regexes.caption.search(t) or keyword in t for t in texts
        ):
            cap_row = tr
        if any(ctx.regexes.source.search(t) for t in texts):
            src_rows.append(tr)
    return cap_row, src_rows


def _assemble_valuation_html(
    ctx: CleanerContext,
    table: Tag,
    resolved_src: str,
) -> str:
    cap_row, src_rows = _find_valuation_meta_rows(ctx, table)
    parts: list[str] = []
    if cap_row is not None:
        cap_html = strip_leading_inline_breaks(
            meta_inline_from_row(ctx, cap_row, preserve_color=True)
        )
        if cap_html:
            parts.append(render_figure_caption_html(ctx.out_cfg, cap_html))
    parts.append(
        render_figure_images_html(
            ctx.out_cfg, [build_block_img_tag(ctx.out_cfg, resolved_src)]
        )
    )
    src_html = cleanup_inline_html(
        "<br/>".join(
            meta_inline_from_row(ctx, row, preserve_color=False) for row in src_rows
        )
    )
    if src_html:
        parts.append(render_figure_source_html(ctx.out_cfg, src_html))
    return "\n".join(p for p in parts if p)


def render_valuation_block(
    ctx: CleanerContext,
    block: Block,
) -> str:
    """Render a weekly valuation table via specialized PNG or fall back to generic data table."""
    if not cfg_bool(ctx.out_cfg, "generate_images", default=True):
        return ""
    png = _ensure_valuation_png(ctx, block)
    if not png:
        if block.table_build is None:
            block.table_build = build_table_spec(ctx, block.tag)
        return render_data_table_block(ctx, block)
    resolved = register_asset(ctx, Path(png).as_uri(), inline=True)
    return _assemble_valuation_html(ctx, block.tag, resolved) if resolved else ""
