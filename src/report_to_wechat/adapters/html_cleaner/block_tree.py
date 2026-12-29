"""Top-level HTML block traversal, TOC/start/stop slicing, media classification, and forecast DOM helpers."""

from __future__ import annotations

import copy
import html
import re
from collections.abc import Iterable, Sequence

from bs4 import BeautifulSoup
from bs4.element import Comment, NavigableString, Tag

from report_to_wechat.adapters.html_cleaner.figure_extractor import (
    extract_figure_segments_from_table,
)
from report_to_wechat.adapters.html_cleaner.inline_renderer import (
    cleanup_inline_html,
    render_body_paragraph_html,
    render_inline_children,
    render_inline_image_container,
    render_list,
)
from report_to_wechat.adapters.html_cleaner.models import (
    Block,
    CleanerContext,
    cfg_bool,
    cfg_str,
    cfg_str_list,
    tag_attr_str,
    tag_has_image,
)
from report_to_wechat.adapters.html_cleaner.table_renderer_bridge import (
    is_valuation_table,
    table_to_text,
)
from report_to_wechat.adapters.html_cleaner.table_spec import (
    build_table_spec,
    is_standalone_caption_cell,
    meta_inline_from_row,
    row_direct_cells,
    select_grid_table,
    table_direct_rows,
    table_first_row_has_table_caption,
    table_source_row_indices,
)
from report_to_wechat.domain.forecast import (
    ForecastBlock,
    is_all_text_bold,
    is_bold_element,
    locate_forecast_start,
)
from report_to_wechat.domain.wechat_style import is_toc_block, normalize_text

_SKIP_CONTAINER_TAGS: frozenset[str] = frozenset(
    {"script", "style", "meta", "link", "title", "head"}
)
_BLOCK_LEAF_TAGS: frozenset[str] = frozenset({"p", "ul", "ol", "table"})
_DIRECT_IMAGE_TAGS: frozenset[str] = frozenset({"img", "v:imagedata"})
HTML_HEADING_TAGS: frozenset[str] = frozenset({"h1", "h2", "h3", "h4", "h5", "h6"})
_BLOCK_LEAF_WITH_HEADINGS: frozenset[str] = _BLOCK_LEAF_TAGS | HTML_HEADING_TAGS
_CONTAINER_TAGS: frozenset[str] = frozenset(
    {"body", "div", "section", "article", "main", "center"}
)
_TOC_HREF_RE = re.compile(r"^#_Toc")
_TABLE_BOOKMARK_RE = re.compile(r"\[Table_\w+\]")
_TOC_PAGE_NUM_RE = re.compile(r"[\s.…·\t]+\d{1,4}\s*$")
_TOC_STYLE_HINT_RE = re.compile(
    r"(?:tableoffigures|toc|mso-tab-count|tab-stops)", re.IGNORECASE
)
_NUMBER_TOKEN = r"(?:\d+(?:\.\d+)*|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e]+)"
_NUMBERED_PREFIX = (
    r"^\s*(?:"
    r"\u7b2c\s*" + _NUMBER_TOKEN + r"\s*(?:\u7ae0|\u8282|\u90e8\u5206)\s*"
    r"|[\uff08(]\s*" + _NUMBER_TOKEN + r"\s*[\uff09)]\s*"
    r"|" + _NUMBER_TOKEN + r"(?:\s*[\u3001.\uff0e:\uff1a\uff09)]\s*|\s+)"
    r")"
)


def _is_direct_image_tag(node: Tag) -> bool:
    name = (node.name or "").lower()
    return name in _DIRECT_IMAGE_TAGS or (name == "v:shape" and tag_has_image(node))


def _wrap_direct_image(node: Tag) -> Tag:
    wrapper = Tag(name="p")
    wrapper.append(copy.copy(node))
    return wrapper


def iter_blocks(root: Tag, *, include_html_headings: bool = False) -> Iterable[Tag]:
    """Yield top-level block tags (`p`/`ul`/`ol`/`table`, direct images, and optionally `h1`–`h6`)."""
    leaf_tags = _BLOCK_LEAF_WITH_HEADINGS if include_html_headings else _BLOCK_LEAF_TAGS
    for child in root.children:
        if isinstance(child, NavigableString) or not isinstance(child, Tag):
            continue
        if child.name in _SKIP_CONTAINER_TAGS:
            continue
        if child.name in leaf_tags:
            yield child
        elif _is_direct_image_tag(child):
            yield _wrap_direct_image(child)
        elif child.name in _CONTAINER_TAGS:
            yield from iter_blocks(child, include_html_headings=include_html_headings)


def mark_toc_blocks(ctx: CleanerContext, blocks: Sequence[Block]) -> None:
    """Flag TOC blocks using domain rules and configured drop-title patterns."""
    if not cfg_bool(ctx.doc_cfg, "remove_toc", default=True):
        return
    drop_titles = cfg_str_list(ctx.doc_cfg, "drop_title_patterns")
    for block in blocks:
        if is_toc_block(
            block.text,
            class_text=block.class_text,
            style_text=block.style_text,
            drop_title_patterns=drop_titles,
        ) or ctx.regexes.toc_entry.search(block.text):
            block.is_toc = True


def _outside_toc_links_text(tag: Tag) -> str:
    pieces: list[str] = []
    for node in tag.find_all(string=True):
        if isinstance(node, Comment):
            continue
        parent_a = node.find_parent("a", href=_TOC_HREF_RE)
        if parent_a is None:
            pieces.append(str(node))
    return "".join(pieces)


def _looks_like_toc_entry(block: Block) -> bool:
    attr_text = f"{block.class_text} {block.style_text}"
    if "tableoffigures" in block.class_text.lower():
        return True
    if block.tag.name != "p":
        return False
    if block.tag.find("a", href=_TOC_HREF_RE) is None:
        return False
    outside = re.sub(r"[\s.…·\t\d]+", "", _outside_toc_links_text(block.tag))
    if outside:
        return False
    return bool(
        _TOC_STYLE_HINT_RE.search(attr_text) or _TOC_PAGE_NUM_RE.search(block.text)
    )


def _start_after_toc(blocks: Sequence[Block], heading_idx: int) -> int:
    """Start at the first content block after the last TOC block before chapter 1."""
    toc_like = [
        j
        for j in range(heading_idx)
        if blocks[j].is_toc or _looks_like_toc_entry(blocks[j])
    ]
    if not toc_like:
        return heading_idx
    for j in range(toc_like[-1] + 1, heading_idx):
        if blocks[j].text or tag_has_image(blocks[j].tag):
            return j
    return heading_idx


def _first_content_block_index(blocks: Sequence[Block]) -> int:
    for idx, block in enumerate(blocks):
        if not block.is_toc and (block.text or block.has_image):
            return idx
    return 0


def find_start_index(ctx: CleanerContext, blocks: Sequence[Block]) -> int:
    """Find the first body block index, preserving any TOC-to-chapter-1 introduction."""
    mode = cfg_str(ctx.doc_cfg, "start_mode", "first_main_heading")
    if mode == "all":
        return 0
    if mode == "first_main_heading":
        for idx, block in enumerate(blocks):
            if (
                not block.is_toc
                and block.text
                and ctx.regexes.main_heading.search(block.text)
            ):
                return _start_after_toc(blocks, idx)
    return _first_content_block_index(blocks)


def _matches_stop_pattern(text: str, compact_len: int, pat: str) -> bool:
    if pat not in text:
        return False
    escaped = re.escape(pat)
    return (
        compact_len <= 30
        or re.match(r"^\s*" + escaped, text) is not None
        or re.match(_NUMBERED_PREFIX + escaped, text) is not None
    )


def find_stop_index(
    ctx: CleanerContext,
    blocks: Sequence[Block],
    start_idx: int,
) -> int:
    """Find the index of the trailing disclaimer / rating section, or `len(blocks)`."""
    stop_patterns = [
        pat.strip()
        for pat in cfg_str_list(ctx.doc_cfg, "stop_at_patterns")
        if pat.strip()
    ]
    if not stop_patterns:
        return len(blocks)
    for idx in range(start_idx, len(blocks)):
        text = blocks[idx].text
        if not text:
            continue
        compact_len = len(re.sub(r"\s+", "", text))
        if any(_matches_stop_pattern(text, compact_len, pat) for pat in stop_patterns):
            return idx
    return len(blocks)


def mark_out_of_range(
    blocks: Sequence[Block],
    start_idx: int,
    stop_idx: int,
) -> None:
    """Drop blocks outside `[start_idx, stop_idx)` and any TOC blocks."""
    for idx, block in enumerate(blocks):
        if idx < start_idx or idx >= stop_idx or block.is_toc:
            block.drop = True


def mark_drop_patterns(ctx: CleanerContext, blocks: Sequence[Block]) -> None:
    """Drop blocks containing any configured `drop_exact_or_contains_patterns`."""
    patterns = [
        pat
        for pat in cfg_str_list(ctx.doc_cfg, "drop_exact_or_contains_patterns")
        if pat
    ]
    for block in blocks:
        if not block.drop and any(pat in block.text for pat in patterns):
            block.drop = True


def _classify_table_block(
    ctx: CleanerContext,
    block: Block,
    *,
    remove_images: bool,
    valuation_taken: bool,
) -> bool:
    if (
        cfg_bool(ctx.doc_cfg, "render_valuation_table", default=False)
        and not remove_images
        and ctx.source_docx_path is not None
        and not valuation_taken
        and is_valuation_table(ctx, block.tag)
    ):
        block.role = "valuation_table"
        return True
    if not remove_images and block.has_image and _try_classify_figure_table(ctx, block):
        return valuation_taken
    _classify_data_table(ctx, block)
    return valuation_taken


def _try_classify_figure_table(ctx: CleanerContext, block: Block) -> bool:
    try:
        segments = extract_figure_segments_from_table(ctx, block.tag)
        if not segments:
            return False
        block.role = "figure_table"
        block.figure_segments = segments
    except Exception as exc:  # noqa: BLE001 - isolate preprocessing failure to block
        block.render_failure = exc
    return True


def _classify_data_table(ctx: CleanerContext, block: Block) -> None:
    if not (
        cfg_bool(ctx.doc_cfg, "render_tables", default=True)
        and cfg_bool(ctx.out_cfg, "generate_images", default=True)
    ):
        return
    try:
        built = build_table_spec(ctx, block.tag)
    except Exception as exc:  # noqa: BLE001 - isolate preprocessing failure to block
        block.render_failure = exc
        return
    if built is not None and built.spec is not None:
        block.role = "data_table"
        block.table_build = built


def _attach_table_caption(ctx: CleanerContext, title: Block, target: Block) -> None:
    built = target.table_build
    if target.role != "data_table" or built is None or built.caption_html:
        return
    if title.has_image or title.tag.find("table") or not ctx.caption_label(title.text):
        return
    rows = table_direct_rows(title.tag)
    if len(rows) != 1:
        return
    cells = row_direct_cells(rows[0])
    if len(cells) != 1 or not is_standalone_caption_cell(cells[0]):
        return
    built.caption_html = meta_inline_from_row(ctx, rows[0], preserve_color=True)
    title.drop = bool(built.caption_html)


def _resolve_unclassified_tables(ctx: CleanerContext, blocks: Sequence[Block]) -> None:
    remove_tables = cfg_bool(ctx.doc_cfg, "remove_tables", default=True)
    for index, block in enumerate(blocks):
        if block.drop or block.render_failure or block.role != "normal":
            continue
        if block.tag.name != "table" or not table_first_row_has_table_caption(
            block.tag
        ):
            continue
        if index + 1 < len(blocks):
            _attach_table_caption(ctx, block, blocks[index + 1])
        if remove_tables:
            block.drop = True


def mark_media_related_blocks(ctx: CleanerContext, blocks: Sequence[Block]) -> None:
    """Classify non-dropped blocks into `valuation_table`, `figure_table`, `data_table`, or `figure_image`."""
    remove_images = cfg_bool(
        ctx.doc_cfg, "remove_images", default=True
    ) or not cfg_bool(ctx.out_cfg, "generate_images", default=True)
    valuation_taken = False
    for block in blocks:
        if block.drop:
            continue
        ctx.current_block_idx = block.idx
        ctx.current_block = block
        if block.tag.name == "table":
            valuation_taken = _classify_table_block(
                ctx,
                block,
                remove_images=remove_images,
                valuation_taken=valuation_taken,
            )
            continue
        if block.has_image and not block.text and not remove_images:
            block.role = "figure_image"
    _resolve_unclassified_tables(ctx, blocks)


def _node_is_bold_ancestor(node: NavigableString, stop_parent: Tag | None) -> bool:
    parent = node.parent
    while parent is not None and parent is not stop_parent:
        if is_bold_element(parent.name or "", tag_attr_str(parent, "style")):
            return True
        parent = parent.parent
    return False


def _block_all_text_bold(block: Tag) -> bool:
    if is_bold_element(block.name or "", tag_attr_str(block, "style")):
        return True
    segments: list[tuple[str, bool]] = []
    for node in block.find_all(string=True):
        if isinstance(node, Comment):
            continue
        text = str(node)
        if not text.strip():
            continue
        segments.append((text, _node_is_bold_ancestor(node, block.parent)))
    return is_all_text_bold(segments)


def _to_forecast_view(block: Tag) -> ForecastBlock:
    imgs = list(block.find_all("img"))
    return ForecastBlock(
        tag_name=block.name or "",
        text=block.get_text(),
        all_text_bold=_block_all_text_bold(block),
        has_image=bool(imgs),
        image_srcs=tuple(tag_attr_str(img, "src") for img in imgs),
    )


def locate_forecast_tables(soup: BeautifulSoup) -> list[Tag]:
    """Locate the trailing `XX三大财务预测表` top-level block slice via `domain.forecast`."""
    body = soup.body if soup.body is not None else soup
    blocks = [child for child in body.children if isinstance(child, Tag)]
    views = [_to_forecast_view(block) for block in blocks]
    start = locate_forecast_start(views)
    return blocks[start:] if start is not None else []


def strip_forecast_tables(soup: BeautifulSoup) -> bool:
    """Remove trailing 3-table forecast blocks from `soup`; return True if stripped."""
    doomed = locate_forecast_tables(soup)
    for block in doomed:
        block.decompose()
    return bool(doomed)


def extract_forecast_tables(soup: BeautifulSoup) -> list[Tag]:
    """Detach and return trailing 3-table forecast blocks from `soup`."""
    blocks = locate_forecast_tables(soup)
    for block in blocks:
        block.extract()
    return blocks


def forecast_blocks_to_views(blocks: Sequence[Tag]) -> list[ForecastBlock]:
    """Convert extracted BeautifulSoup forecast tags into pure `ForecastBlock` views."""
    return [_to_forecast_view(block) for block in blocks]


_SUMMARY_BODY_STYLE_RE = re.compile(r"\bbody\s*\{([^{}]+)\}")


def assemble_merged_body_soup(
    soup: BeautifulSoup,
    fragments: Sequence[str],
    forecast_blocks: Sequence[Tag],
    *,
    summary_only: bool,
) -> None:
    """Merge summary/TOC fragments and optional forecast blocks into `soup.body`."""
    body = soup.body
    if body is None:
        return
    if summary_only:
        body.clear()
        for style in soup.find_all("style"):
            body_rule = _SUMMARY_BODY_STYLE_RE.search(style.get_text())
            if body_rule:
                body["style"] = body_rule.group(1).strip()
            style.decompose()
    for fragment in reversed(fragments):
        body.insert(0, BeautifulSoup(fragment, "html.parser"))
    for block in forecast_blocks:
        body.append(block)


def _render_outer_text_node(
    ctx: CleanerContext,
    node: Tag,
    *,
    images_enabled: bool,
    include_headings: bool,
) -> str:
    has_img = tag_has_image(node)
    inner = cleanup_inline_html(
        render_inline_children(ctx, node, include_images=images_enabled and has_img)
    )
    if not inner:
        return ""
    name = (node.name or "").lower()
    if (
        include_headings
        and name in HTML_HEADING_TAGS
        and cfg_bool(ctx.doc_cfg, "heading_as_bold_paragraph", default=True)
    ):
        inner = f"<strong>{inner}</strong>"
    return render_body_paragraph_html(ctx.out_cfg, inner)


def _is_ignored_outer_text(text: str) -> bool:
    return not text or _TABLE_BOOKMARK_RE.fullmatch(text) is not None


def _render_outer_table(ctx: CleanerContext, node: Tag, *, has_img: bool) -> str:
    text_part = table_to_text(ctx, node)
    img_part = render_inline_image_container(ctx, node) if has_img else ""
    return "\n".join(p for p in (text_part, img_part) if p)


def _render_outer_leaf(
    ctx: CleanerContext, node: Tag, *, images_enabled: bool, include_headings: bool
) -> str:
    name = (node.name or "").lower()
    if _is_direct_image_tag(node):
        return (
            render_inline_image_container(ctx, _wrap_direct_image(node))
            if images_enabled
            else ""
        )
    has_img = images_enabled and tag_has_image(node)
    if name == "table":
        return _render_outer_table(ctx, node, has_img=has_img)
    if name in {"ul", "ol"}:
        return render_list(ctx, node, include_images=has_img)
    if _is_ignored_outer_text(normalize_text(node.get_text(" ", strip=True))):
        return render_inline_image_container(ctx, node) if has_img else ""
    return _render_outer_text_node(
        ctx, node, images_enabled=images_enabled, include_headings=include_headings
    )


def _outer_navigable_text(node: NavigableString) -> str:
    text = "" if isinstance(node, Comment) else normalize_text(str(node))
    return "" if _is_ignored_outer_text(text) else text


def _emit_outer_children(
    ctx: CleanerContext, parent: Tag, target: tuple[Tag, str, bool], out: list[str]
) -> bool:
    return any([_emit_outer_node(ctx, c, target, out) for c in parent.children])


def _should_recurse_outer_tag(node: Tag, grid_table: Tag) -> bool:
    return node.name in _CONTAINER_TAGS or any(
        t is grid_table for t in node.find_all("table")
    )


def _emit_outer_node(
    ctx: CleanerContext, node: object, target: tuple[Tag, str, bool], out: list[str]
) -> bool:
    grid_table, table_html, images_enabled = target
    if node is grid_table:
        if table_html:
            out.append(table_html)
        return True
    if isinstance(node, NavigableString):
        if text := _outer_navigable_text(node):
            out.append(render_body_paragraph_html(ctx.out_cfg, html.escape(text)))
        return False
    if not isinstance(node, Tag) or node.name in _SKIP_CONTAINER_TAGS:
        return False
    if _should_recurse_outer_tag(node, grid_table):
        return _emit_outer_children(ctx, node, target, out)
    include_headings = cfg_bool(ctx.doc_cfg, "include_html_headings", default=False)
    rendered = _render_outer_leaf(
        ctx, node, images_enabled=images_enabled, include_headings=include_headings
    )
    if rendered:
        out.append(rendered)
    return False


def _emit_outer_rows(
    ctx: CleanerContext,
    rows: Sequence[Tag],
    skip_rows: set[int],
    target: tuple[Tag, str, bool],
) -> tuple[list[str], bool]:
    parts: list[str] = []
    emitted_grid = False
    for row_idx, tr in enumerate(rows):
        if row_idx in skip_rows:
            continue
        for cell in row_direct_cells(tr):
            emitted_grid = (
                _emit_outer_children(ctx, cell, target, parts) or emitted_grid
            )
    return parts, emitted_grid


def render_uncaptioned_nested_table(
    ctx: CleanerContext, block: Block, table_html: str, *, images_enabled: bool
) -> str:
    """Preserve outer images and prose around a nested `data_table` in uncaptioned wrapper frames."""
    grid_table = select_grid_table(block.tag)
    if grid_table is None or grid_table is block.tag:
        return table_html
    rows = table_direct_rows(block.tag)
    built = block.table_build
    skip_rows = (
        set(table_source_row_indices(rows, ctx.regexes.source))
        if built is not None and built.source_html
        else set()
    )
    target = (grid_table, table_html, images_enabled)
    parts, emitted_grid = _emit_outer_rows(ctx, rows, skip_rows, target)
    if not emitted_grid and table_html:
        parts.append(table_html)
    return "\n".join(parts)
