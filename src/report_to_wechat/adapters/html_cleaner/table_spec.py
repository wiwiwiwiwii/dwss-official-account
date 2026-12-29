"""HTML table DOM inspection, caption/source meta-row extraction, and `TableSpec` building."""

from __future__ import annotations

import copy
import html
import re
from collections.abc import Sequence
from dataclasses import dataclass

from bs4.element import (
    Comment,
    Declaration,
    Doctype,
    NavigableString,
    ProcessingInstruction,
    Tag,
)

from report_to_wechat.adapters.html_cleaner.asset_inliner import resolve_local_image
from report_to_wechat.adapters.html_cleaner.inline_renderer import (
    cleanup_inline_html,
    render_inline_children,
    strip_leading_inline_breaks,
    tag_is_bold,
)
from report_to_wechat.adapters.html_cleaner.models import (
    CleanerContext,
    TableBuild,
    cfg_bool,
    image_srcs,
    tag_attr_str,
    tag_has_image,
    tag_own_text_excluding,
)
from report_to_wechat.adapters.image_render import TableCellSpec, TableSpec
from report_to_wechat.domain.wechat_style import CAPTION_RE, normalize_text

_META_MAX_SKIP = 2
_RE_META_AUX = re.compile(
    r"^\s*(?:"
    r"单位\s*[:：（(/]"
    r"|(?:备注|備註|注释|註釋|说明|說明|注|註)\s*\d*\s*[:：]"
    r"|(?:notes?|unit)\s*[:：]"
    r")",
    re.IGNORECASE,
)
_TABLE_BOOKMARK_RE = re.compile(r"\[Table_\w+\]")
_TEXT_ALIGN_RE = re.compile(r"text-align\s*:\s*(left|right|center)")
_ALIGN_MAP: dict[str, str] = {"left": "l", "right": "r", "center": "c"}
_IGNORED_PLAIN_TAGS: frozenset[str] = frozenset(
    {"script", "style", "img", "object", "svg", "v:shape", "v:imagedata"}
)
_IGNORED_TEXT_NODES = (Comment, Declaration, Doctype, ProcessingInstruction)
_CELL_HEADING_TAGS: tuple[str, ...] = ("p", "h1", "h2", "h3", "h4", "h5", "h6")
_NUM_RE = r"(?:\d+(?:\.\d*)?|\.\d+)"


@dataclass(slots=True)
class _PlacedCell:
    r: int
    c: int
    rs: int
    cs: int
    cell: Tag
    lines: tuple[str, ...]
    images: tuple[str, ...]

    @property
    def has_content(self) -> bool:
        return bool(self.lines or self.images)


def table_direct_rows(table: Tag) -> list[Tag]:
    """Return direct `<tr>` elements belonging to `table`, excluding nested tables."""
    return [tr for tr in table.find_all("tr") if tr.find_parent("table") is table]


def row_direct_cells(tr: Tag) -> list[Tag]:
    """Return direct `<td>`/`<th>` children of a table row."""
    return list(tr.find_all(["td", "th"], recursive=False))


def cell_own_text(cell: Tag) -> str:
    """Extract text owned directly by `cell`, excluding nested `<table>` text."""
    return tag_own_text_excluding(cell, skip_tag="table")


def _plain_with_breaks(node: object) -> str:
    if isinstance(node, _IGNORED_TEXT_NODES):
        return ""
    if isinstance(node, NavigableString):
        return str(node).replace("\xa0", " ")
    if not isinstance(node, Tag):
        return ""
    name = (node.name or "").lower()
    if name in _IGNORED_PLAIN_TAGS:
        return ""
    if name == "br":
        return "\n"
    return "".join(_plain_with_breaks(child) for child in node.children)


def cell_plain_lines(cell: Tag, *, include_headings: bool = False) -> tuple[str, ...]:
    """Split a table cell into normalized plain-text lines, dropping `[Table_*]` markers."""
    tags: str | tuple[str, ...] = _CELL_HEADING_TAGS if include_headings else "p"
    paras = list(cell.find_all(tags))
    chunks: list[Tag] = paras if paras else [cell]
    lines: list[str] = []
    for chunk in chunks:
        for raw_line in _plain_with_breaks(chunk).split("\n"):
            line = normalize_text(raw_line)
            if line and _TABLE_BOOKMARK_RE.fullmatch(line) is None:
                lines.append(line)
    return tuple(lines)


def cell_align(cell: Tag) -> str | None:
    """Read horizontal alignment (`l`/`c`/`r`) from a cell or its `<p>` children."""
    elements = list(cell.find_all("p"))
    elements.append(cell)
    for el in elements:
        style = tag_attr_str(el, "style").lower()
        match = _TEXT_ALIGN_RE.search(style)
        if match:
            return _ALIGN_MAP[match.group(1)]
        align = tag_attr_str(el, "align").lower()
        if align in _ALIGN_MAP:
            return _ALIGN_MAP[align]
    return None


def cell_is_bold(cell: Tag) -> bool:
    """Return True when every non-whitespace text node inside `cell` is bold."""
    flags: list[bool] = []

    def walk(node: object, *, bold: bool) -> None:
        if isinstance(node, _IGNORED_TEXT_NODES):
            return
        if isinstance(node, NavigableString):
            if str(node).strip():
                flags.append(bold)
            return
        if not isinstance(node, Tag):
            return
        next_bold = bold or tag_is_bold(node)
        for child in node.children:
            walk(child, bold=next_bold)

    walk(cell, bold=False)
    return bool(flags) and all(flags)


def cell_image_files(ctx: CleanerContext, cell: Tag) -> tuple[str, ...]:
    """Resolve readable local image paths inside `cell`, noting any missing files."""
    files: list[str] = []
    for node in cell.find_all(["img", "v:imagedata"]):
        src = (
            tag_attr_str(node, "src")
            or tag_attr_str(node, "o:href")
            or tag_attr_str(node, "href")
        )
        resolved = resolve_local_image(ctx, src)
        if resolved:
            files.append(resolved)
        elif ctx.current_block is not None:
            ctx.note_failed(
                ctx.current_block,
                "中有单元格图片无法读取（表图中该格留空）",
                "image not found",
            )
        else:
            ctx.note_render_problem(
                f"表格单元格里的图片无法读取：{src.strip()[:120]!r}"
            )
    return tuple(files)


def _parse_float_safe(text: str) -> float:
    try:
        return float(text)
    except ValueError:
        return 0.0


def _img_display_dim(node: Tag, which: str) -> float:
    raw = tag_attr_str(node, which).strip()
    match = re.match(rf"({_NUM_RE})", raw)
    if match:
        return _parse_float_safe(match.group(1))
    style = tag_attr_str(node, "style")
    style_match = re.search(
        rf"{which}\s*:\s*({_NUM_RE})\s*(px|pt)?", style, re.IGNORECASE
    )
    if style_match:
        value = _parse_float_safe(style_match.group(1))
        return (
            value * (4.0 / 3.0)
            if (style_match.group(2) or "").lower() == "pt"
            else value
        )
    return 0.0


def _img_is_big(node: Tag) -> bool:
    return (
        _img_display_dim(node, "width") >= 260
        or _img_display_dim(node, "height") >= 180
    )


def _table_qualifies_as_grid(table: Tag) -> bool:
    rows = table_direct_rows(table)
    if len(rows) < 2:
        return False
    max_text_cols = max(
        (
            sum(1 for c in row_direct_cells(tr) if normalize_text(cell_own_text(c)))
            for tr in rows
        ),
        default=0,
    )
    return max_text_cols >= 2


def select_grid_table(table: Tag) -> Tag | None:
    """Choose the data-grid `<table>` from `table` or its largest nested grid table."""
    if _table_qualifies_as_grid(table):
        return table
    best: Tag | None = None
    best_cells = -1
    for candidate in table.find_all("table"):
        if candidate is table:
            continue
        if not _table_qualifies_as_grid(candidate):
            continue
        cell_count = sum(
            len(row_direct_cells(tr)) for tr in table_direct_rows(candidate)
        )
        if cell_count > best_cells:
            best_cells = cell_count
            best = candidate
    return best


def has_chart_like_image(table: Tag) -> bool:
    """Return True if a pure-image row inside `table`'s grid holds a large chart image."""
    grid = select_grid_table(table) or table
    for tr in table_direct_rows(grid):
        cells = row_direct_cells(tr)
        if any(normalize_text(cell_own_text(c)) for c in cells):
            continue
        for cell in cells:
            for node in cell.find_all(["img", "v:imagedata"]):
                if _img_is_big(node):
                    return True
    return False


def looks_dense_grid(
    table: Tag,
    re_caption: re.Pattern[str],
    re_source: re.Pattern[str],
) -> bool:
    """Return True when `table` contains >= 2 dense data rows (with text + >= 2 content cells)."""
    grid = select_grid_table(table) or table
    dense_rows = 0
    for tr in table_direct_rows(grid):
        row_text = normalize_text(tr.get_text(" ", strip=True))
        if re_caption.search(row_text) or re_source.search(row_text):
            continue
        if _is_dense_data_row(tr):
            dense_rows += 1
    return dense_rows >= 2


def _is_dense_data_row(tr: Tag) -> bool:
    text_cells = 0
    content_cells = 0
    for cell in row_direct_cells(tr):
        has_text = bool(normalize_text(cell_own_text(cell)))
        if has_text:
            text_cells += 1
        if has_text or tag_has_image(cell):
            content_cells += 1
    return content_cells >= 2 and text_cells >= 1


def table_first_row_has_table_caption(table: Tag) -> bool:
    """Return True if the first table row starts with a `表N：` caption."""
    rows = list(table.find_all("tr"))
    if not rows:
        return False
    for cell in row_direct_cells(rows[0]):
        stripped = normalize_text(cell.get_text(" ", strip=True)).lstrip()
        if stripped.startswith("表") and re.search(r"\d+[：:]", stripped):
            return True
    return False


def _meta_row(
    rows: Sequence[Tag],
    regex: re.Pattern[str],
    *,
    from_top: bool,
) -> tuple[int | None, list[int]]:
    order = range(len(rows)) if from_top else range(len(rows) - 1, -1, -1)
    skipped: list[int] = []
    for idx in order:
        cells = [
            c for c in row_direct_cells(rows[idx]) if normalize_text(cell_own_text(c))
        ]
        if not cells:
            continue
        lead = normalize_text(cell_own_text(cells[0]))
        if regex.search(lead):
            return idx, skipped
        if len(cells) == 1 and _RE_META_AUX.match(lead):
            skipped.append(idx)
            if len(skipped) > _META_MAX_SKIP:
                return None, []
            continue
        return None, []
    return None, []


def _adjacent_aux(rows: Sequence[Tag], idx: int, step: int) -> list[int]:
    out: list[int] = []
    pos = idx + step
    while 0 <= pos < len(rows):
        cells = [
            c for c in row_direct_cells(rows[pos]) if normalize_text(cell_own_text(c))
        ]
        if len(cells) != 1 or not _RE_META_AUX.match(
            normalize_text(cell_own_text(cells[0]))
        ):
            break
        out.append(pos)
        pos += step
    return out


def _joined_table_caption(cell: Tag) -> str:
    paras = cell.find_all("p", recursive=False)
    if len(paras) < 3 or tag_has_image(cell):
        return ""
    fragments: list[str] = []
    numbers: list[int] = []
    for para in paras:
        text = normalize_text(para.get_text())
        match = CAPTION_RE.match(text)
        if not match or match[1] != "表":
            return ""
        numbers.append(int(match[2]))
        fragments.append(text[match.end() :].strip())
    if not fragments[0] or not fragments[-1] or any(fragments[1:-1]):
        return ""
    if numbers != list(range(numbers[0], numbers[0] + len(numbers))):
        return ""
    return html.escape(normalize_text(paras[0].get_text()) + fragments[-1])


def is_standalone_caption_cell(cell: Tag) -> bool:
    """Check the paragraph shape of an isolated table caption cell."""
    paragraphs = [p for p in cell.find_all("p") if normalize_text(p.get_text())]
    return len(paragraphs) == 1 or bool(_joined_table_caption(cell))


def _table_meta_inline(
    ctx: CleanerContext,
    cell: Tag,
    *,
    preserve_color: bool,
) -> str:
    clone = copy.copy(cell)
    for nested in clone.find_all("table"):
        nested.decompose()
    if caption := _joined_table_caption(clone):
        return caption
    return cleanup_inline_html(
        render_inline_children(ctx, clone, preserve_color=preserve_color)
    )


def meta_inline_from_row(
    ctx: CleanerContext,
    row: Tag,
    *,
    preserve_color: bool,
) -> str:
    """Render all non-empty direct cells of a caption/source row into inline HTML."""
    parts: list[str] = []
    for cell in row_direct_cells(row):
        if not normalize_text(cell_own_text(cell)):
            continue
        seg = _table_meta_inline(ctx, cell, preserve_color=preserve_color)
        if seg:
            parts.append(seg)
    return cleanup_inline_html(" ".join(parts))


def _join_meta_rows(
    ctx: CleanerContext,
    meta_rows: Sequence[Tag],
    indices: Sequence[int],
    *,
    preserve_color: bool,
) -> str:
    parts = [
        meta_inline_from_row(ctx, meta_rows[j], preserve_color=preserve_color)
        for j in indices
    ]
    return cleanup_inline_html("<br/>".join(seg for seg in parts if seg))


def _parse_span_attr(cell: Tag, attr: str) -> int:
    try:
        return max(1, int((tag_attr_str(cell, attr) or "1").strip()))
    except ValueError:
        return 1


def _place_grid_cells(
    ctx: CleanerContext,
    trs: Sequence[Tag],
) -> tuple[list[_PlacedCell], int]:
    placed: list[_PlacedCell] = []
    occupied: set[tuple[int, int]] = set()
    ncols = 0
    include_headings = cfg_bool(ctx.doc_cfg, "include_html_headings", default=False)
    for r, tr in enumerate(trs):
        c = 0
        for cell in row_direct_cells(tr):
            while (r, c) in occupied:
                c += 1
            cs = _parse_span_attr(cell, "colspan")
            rs = _parse_span_attr(cell, "rowspan")
            lines = cell_plain_lines(cell, include_headings=include_headings)
            placed.append(
                _PlacedCell(r, c, rs, cs, cell, lines, cell_image_files(ctx, cell))
            )
            occupied.update((r + dr, c + dc) for dr in range(rs) for dc in range(cs))
            c += cs
            ncols = max(ncols, c)
    return placed, ncols


def _select_kept_rows(
    placed: Sequence[_PlacedCell],
    nrows: int,
    exclude_rows: set[int],
) -> list[int]:
    return [
        r
        for r in range(nrows)
        if r not in exclude_rows
        and any(p.has_content and p.r <= r < p.r + p.rs for p in placed)
    ]


def _ensure_spanning_cols_kept(
    placed: Sequence[_PlacedCell],
    kept_set_rows: set[int],
    kept_set_cols: set[int],
) -> None:
    for p in placed:
        if p.r not in kept_set_rows or p.cs <= 1 or not p.has_content:
            continue
        if not any(c in kept_set_cols for c in range(p.c, p.c + p.cs)):
            kept_set_cols.add(p.c)


def _select_kept_cols(
    placed: Sequence[_PlacedCell],
    kept_set_rows: set[int],
    ncols: int,
) -> list[int]:
    single_col_hits = {
        p.c for p in placed if p.r in kept_set_rows and p.cs == 1 and p.has_content
    }
    kept_set_cols = single_col_hits or set(range(ncols))
    _ensure_spanning_cols_kept(placed, kept_set_rows, kept_set_cols)
    return sorted(kept_set_cols)


def _remap_spec_cells(
    ctx: CleanerContext,
    placed: Sequence[_PlacedCell],
    rowpos: dict[int, int],
    colpos: dict[int, int],
) -> list[TableCellSpec]:
    spec_cells: list[TableCellSpec] = []
    for p in placed:
        if p.r not in rowpos:
            continue
        rspan = [r for r in range(p.r, p.r + p.rs) if r in rowpos]
        cspan = [c for c in range(p.c, p.c + p.cs) if c in colpos]
        if not rspan or not cspan:
            continue
        spec_cells.append(
            TableCellSpec(
                r=rowpos[rspan[0]],
                c=colpos[cspan[0]],
                rs=len(rspan),
                cs=len(cspan),
                lines=p.lines,
                align=cell_align(p.cell),
                bold=cell_is_bold(p.cell),
                images=p.images,
            )
        )
        for src in image_srcs(p.cell):
            ctx.note_visited_image(src)
    return spec_cells


def _infer_header_rows(nrows: int, cells: Sequence[TableCellSpec]) -> int:
    if nrows >= 3 and any(cell.r == 0 and cell.cs > 1 for cell in cells):
        return 2
    return 1


def grid_rows_to_spec(
    ctx: CleanerContext,
    trs: Sequence[Tag],
    exclude_rows: set[int],
) -> TableSpec | None:
    """Convert filtered HTML `<tr>` rows into a compact `TableSpec`, or None."""
    if not trs:
        return None
    placed, ncols = _place_grid_cells(ctx, trs)
    kept_rows = _select_kept_rows(placed, len(trs), exclude_rows) if ncols > 0 else []
    kept_cols = _select_kept_cols(placed, set(kept_rows), ncols) if kept_rows else []
    if len(kept_cols) < 2:
        return None
    rowpos = {old: idx for idx, old in enumerate(kept_rows)}
    colpos = {old: idx for idx, old in enumerate(kept_cols)}
    spec_cells = _remap_spec_cells(ctx, placed, rowpos, colpos)
    if not spec_cells:
        return None
    return TableSpec(
        ncols=len(kept_cols),
        nrows=len(kept_rows),
        header_rows=_infer_header_rows(len(kept_rows), spec_cells),
        cells=tuple(spec_cells),
    )


def table_source_row_indices(
    rows: Sequence[Tag],
    source_re: re.Pattern[str],
    exclude: Sequence[int] = (),
) -> list[int]:
    """Return sorted row indices belonging to a trailing source/note block."""
    src_i, src_skip = _meta_row(rows, source_re, from_top=False)
    if src_i is None:
        return []
    return sorted({src_i, *src_skip, *_adjacent_aux(rows, src_i, -1)} - set(exclude))


def build_table_spec(ctx: CleanerContext, table: Tag) -> TableBuild | None:
    """Parse an HTML `<table>` into `TableBuild` (grid spec + caption/source HTML)."""
    grid_table = select_grid_table(table)
    if grid_table is None:
        return None
    nested_mode = grid_table is not table
    grid_rows = table_direct_rows(grid_table)
    meta_rows = table_direct_rows(table) if nested_mode else grid_rows
    cap_i, cap_skip = _meta_row(meta_rows, ctx.regexes.caption, from_top=True)
    cap_idx = (
        sorted({cap_i, *cap_skip, *_adjacent_aux(meta_rows, cap_i, +1)})
        if cap_i is not None
        else []
    )
    src_idx = table_source_row_indices(meta_rows, ctx.regexes.source, cap_idx)
    exclude_rows: set[int] = set() if nested_mode else set(cap_idx) | set(src_idx)
    cap_html = _join_meta_rows(ctx, meta_rows, cap_idx, preserve_color=True)
    caption_html = strip_leading_inline_breaks(cap_html) if cap_idx else ""
    source_html = (
        _join_meta_rows(ctx, meta_rows, src_idx, preserve_color=False)
        if src_idx
        else ""
    )
    spec = grid_rows_to_spec(ctx, grid_rows, exclude_rows)
    return TableBuild(spec=spec, caption_html=caption_html, source_html=source_html)
