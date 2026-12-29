"""Shared OOXML .docx summary extractor with exact Word COM parity."""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from enum import StrEnum
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.docx_captions import (
    is_showing_placeholder,
    iter_mc_children,
    should_skip_final_node,
    w_tag,
)
from report_to_wechat.adapters.ooxml.docx_package import DocxPackage, open_docx_package
from report_to_wechat.adapters.ooxml.docx_runs import (
    IncompleteFieldError,
    ParagraphUnit,
    collect_bookmarked_sequence_leaves,
    collect_sequence_leaves,
    explicit_cover_units,
    is_page_separator,
    iter_paragraph_units,
    table_style_id_of,
)
from report_to_wechat.adapters.ooxml.docx_styles import DocxStyleResolver
from report_to_wechat.domain.titles import strip_stock_ticker
from report_to_wechat.domain.wechat_style import (
    FormatLeaf,
    ascii_minus_is_content_prefix,
    cleanup_inline_html,
    cover_summary_span,
    format_leaves_to_html,
    inline_skip_count,
    leading_bullet_prefix_length,
    render_bullet_item_html,
    render_bullet_list_html,
    render_heading_spacer_html,
    render_subheading_html,
    wrap_summary_document,
)


class SummaryExtractStatus(StrEnum):
    """Outcome of attempting OOXML summary extraction on a `.docx` file."""

    EXTRACTED = "extracted"
    NEEDS_NATIVE = "needs_native"
    ABSENT = "absent"


@dataclass(frozen=True, slots=True)
class SummaryExtractResult:
    """Structured result returned by `extract_docx_summary`."""

    status: SummaryExtractStatus
    html: str = ""
    reason: str = ""


@dataclass(frozen=True, slots=True)
class _ParsedParagraph:
    raw_text: str
    plain_text: str
    leaves: tuple[FormatLeaf, ...]
    is_bullet: bool
    is_left_aligned: bool
    has_no_indent: bool


@dataclass(frozen=True, slots=True)
class _SummaryConfigView:
    out_cfg: Mapping[str, object]
    style_cfg: Mapping[str, object]
    re_leading_marker: re.Pattern[str]
    re_bullet_chars: re.Pattern[str]
    re_space: re.Pattern[str]
    control_keywords: tuple[str, ...]
    start_heading_keywords: tuple[str, ...]
    strip_leading_markers: bool
    fallback_to_first_page: bool
    detect_heading_by_neighbors: bool
    require_left_align: bool
    heading_blank_line_before: bool
    require_report_markers: bool


def _sub_map(cfg: Mapping[str, object], key: str) -> Mapping[str, object]:
    raw = cfg.get(key)
    return raw if isinstance(raw, Mapping) else {}


def _str_opt(cfg: Mapping[str, object], key: str, default: str) -> str:
    raw = cfg.get(key, default)
    return str(default if raw is None else raw)


def _bool_opt(cfg: Mapping[str, object], key: str, *, default: bool) -> bool:
    raw = cfg.get(key, default)
    return bool(default if raw is None else raw)


def _str_tuple_opt(cfg: Mapping[str, object], key: str) -> tuple[str, ...]:
    raw = cfg.get(key, ())
    return tuple(str(item) for item in raw) if isinstance(raw, (list, tuple)) else ()


def _parse_summary_config(cfg: Mapping[str, object]) -> _SummaryConfigView:
    out_cfg = _sub_map(cfg, "output")
    sum_cfg = _sub_map(cfg, "summary")
    style_cfg = _sub_map(cfg, "styles")
    match_cfg = _sub_map(cfg, "matching")
    return _SummaryConfigView(
        out_cfg=out_cfg,
        style_cfg=style_cfg,
        re_leading_marker=re.compile(
            _str_opt(match_cfg, "leading_marker_regex", r"^\[[A-Za-z0-9_]+\]")
        ),
        re_bullet_chars=re.compile(
            _str_opt(
                match_cfg,
                "bullet_chars_regex",
                r"^[\u25A0\u25AA\u25CF\u2022\u2027\u00B7\-\*]+",
            )
        ),
        re_space=re.compile(_str_opt(match_cfg, "space_regex", r"\s+")),
        control_keywords=_str_tuple_opt(sum_cfg, "control_name_keywords"),
        start_heading_keywords=_str_tuple_opt(sum_cfg, "start_heading_keywords"),
        strip_leading_markers=_bool_opt(sum_cfg, "strip_leading_markers", default=True),
        fallback_to_first_page=_bool_opt(
            sum_cfg, "fallback_to_first_page", default=True
        ),
        detect_heading_by_neighbors=_bool_opt(
            sum_cfg, "detect_heading_by_neighbors", default=True
        ),
        require_left_align=_bool_opt(
            sum_cfg, "require_left_align_for_heading", default=True
        ),
        heading_blank_line_before=_bool_opt(
            style_cfg, "heading_blank_line_before", default=True
        ),
        require_report_markers=_bool_opt(
            sum_cfg, "require_report_markers", default=False
        ),
    )


def _sdt_matching_content(
    node: ET.Element, ns: str, view: _SummaryConfigView
) -> ET.Element | None:
    props = node.find(w_tag("sdtPr", ns))
    content = node.find(w_tag("sdtContent", ns))
    if props is None or content is None or is_showing_placeholder(props, ns):
        return None
    val_attr = w_tag("val", ns)
    alias_el = props.find(w_tag("alias", ns))
    tag_el = props.find(w_tag("tag", ns))
    alias = view.re_space.sub(
        " ", (alias_el.get(val_attr) if alias_el is not None else "") or ""
    ).strip()
    tag = view.re_space.sub(
        " ", (tag_el.get(val_attr) if tag_el is not None else "") or ""
    ).strip()
    hay = f"{alias} {tag}"
    return content if any(kw in hay for kw in view.control_keywords) else None


@dataclass(frozen=True, slots=True)
class _MatchedSummarySdt:
    content: ET.Element
    enclosing_para: ET.Element | None
    tbl_style_id: str | None
    in_table: bool


def _find_summary_sdt(
    doc_root: ET.Element, ns: str, view: _SummaryConfigView
) -> _MatchedSummarySdt | None:
    sdt_tag, p_tag, tbl_tag = w_tag("sdt", ns), w_tag("p", ns), w_tag("tbl", ns)
    skipped = frozenset(
        (w_tag("del", ns), w_tag("moveFrom", ns), w_tag("txbxContent", ns))
    )
    stack: list[tuple[ET.Element, ET.Element | None, str | None, bool]] = [
        (child, None, None, False)
        for child in reversed(list(iter_mc_children(doc_root)))
    ]
    while stack:
        node, enc_p, tbl_style, in_tbl = stack.pop()
        if should_skip_final_node(node, ns, skipped):
            continue
        if node.tag == sdt_tag:
            matched = _sdt_matching_content(node, ns, view)
            if matched is not None:
                return _MatchedSummarySdt(matched, enc_p, tbl_style, in_tbl)
        next_p = node if node.tag == p_tag else enc_p
        next_tbl = table_style_id_of(node, ns) if node.tag == tbl_tag else tbl_style
        next_in_tbl = in_tbl or node.tag == tbl_tag
        stack.extend(
            (ch, next_p, next_tbl, next_in_tbl)
            for ch in reversed(list(iter_mc_children(node)))
        )
    return None


def _build_parsed_paragraph(
    para: ET.Element,
    leaves: tuple[FormatLeaf, ...],
    resolver: DocxStyleResolver,
    view: _SummaryConfigView,
) -> _ParsedParagraph:
    raw_text = "".join(text for text, _ in leaves)
    norm_raw = view.re_space.sub(
        " ", raw_text.replace("\r", " ").replace("\x07", " ").replace("\x0b", " ")
    ).strip()
    plain = view.re_space.sub(
        " ", norm_raw.replace("\xa0", " ").replace("\t", " ")
    ).strip()
    if view.strip_leading_markers:
        plain = view.re_leading_marker.sub("", plain).strip()
    skip = leading_bullet_prefix_length(plain, view.re_bullet_chars)
    plain = plain[skip:].strip() if skip else plain
    is_bullet = bool(plain) and (
        resolver.paragraph_has_list_numbering(para)
        or norm_raw.startswith("\uf06e")
        or (
            not ascii_minus_is_content_prefix(norm_raw)
            and bool(view.re_bullet_chars.search(norm_raw))
        )
    )
    left_aligned, no_indent = resolver.paragraph_heading_geometry(para)
    return _ParsedParagraph(raw_text, plain, leaves, is_bullet, left_aligned, no_indent)


def _compute_next_bullets(parsed: Sequence[_ParsedParagraph]) -> list[bool]:
    next_bullets: list[bool] = []
    last = False
    for entry in reversed(parsed):
        next_bullets.append(last)
        if entry.plain_text:
            last = entry.is_bullet
    next_bullets.reverse()
    return next_bullets


def _is_summary_heading(
    entry: _ParsedParagraph, *, next_bullet: bool, view: _SummaryConfigView
) -> bool:
    if entry.is_bullet or not entry.plain_text:
        return False
    normalized = view.re_space.sub(" ", entry.plain_text).strip()
    if any(
        normalized == kw or normalized.startswith(kw)
        for kw in view.start_heading_keywords
    ):
        return True
    if not (view.detect_heading_by_neighbors and next_bullet):
        return False
    return (
        not view.require_left_align or entry.is_left_aligned
    ) and entry.has_no_indent


def _slice_from_neighbor_heading(
    parsed: Sequence[_ParsedParagraph], view: _SummaryConfigView
) -> Sequence[_ParsedParagraph]:
    next_bullets = _compute_next_bullets(parsed)
    for idx, entry in enumerate(parsed):
        if _is_summary_heading(entry, next_bullet=next_bullets[idx], view=view):
            return parsed[idx:]
    return ()


def _has_stock_cover_markers(visible: Sequence[_ParsedParagraph]) -> bool:
    has_ticker = any(
        strip_stock_ticker(text) != text
        for entry in visible[:3]
        if (text := entry.raw_text.strip())
    )
    if not has_ticker:
        return False
    return any(
        entry.raw_text.strip()
        .lstrip("\uf06e \t")
        .startswith(("风险提示：", "风险提示:"))
        for entry in visible
    )


def _slice_from_start_keyword(
    parsed: Sequence[_ParsedParagraph], view: _SummaryConfigView, scope: _TargetScope
) -> Sequence[_ParsedParagraph] | None:
    for idx, entry in enumerate(parsed):
        if entry.plain_text and entry.plain_text.startswith(
            view.start_heading_keywords
        ):
            return () if scope == _TargetScope() else parsed[idx:]
    return None


def _slice_page1_paragraphs(
    parsed: Sequence[_ParsedParagraph], view: _SummaryConfigView, scope: _TargetScope
) -> Sequence[_ParsedParagraph]:
    visible = [entry for entry in parsed if entry.raw_text.strip()]
    allow_loose = not view.require_report_markers or _has_stock_cover_markers(visible)
    if allow_loose:
        keyword_slice = _slice_from_start_keyword(parsed, view, scope)
        if keyword_slice is not None:
            return keyword_slice
    cover = cover_summary_span([(e.raw_text.strip(), e.is_bullet) for e in visible])
    if cover is not None:
        return visible[cover[0] : cover[1]]
    if scope == _TargetScope() or not allow_loose:
        return ()
    return _slice_from_neighbor_heading(parsed, view)


def _render_inline_entry(
    entry: _ParsedParagraph, view: _SummaryConfigView, *, is_bullet: bool
) -> str:
    skip_count = inline_skip_count(
        entry.raw_text,
        view.re_leading_marker,
        strip_leading_markers=view.strip_leading_markers,
        is_bullet=is_bullet,
    )
    return cleanup_inline_html(
        format_leaves_to_html(entry.leaves, skip_count), view.re_space
    )


def _append_heading(
    items: list[str], entry: _ParsedParagraph, view: _SummaryConfigView
) -> None:
    inner = _render_inline_entry(entry, view, is_bullet=False)
    if not inner:
        return
    if view.heading_blank_line_before:
        items.append(render_heading_spacer_html(view.style_cfg))
    items.append(render_subheading_html(view.style_cfg, inner))


def _append_bullet_group(
    items: list[str],
    parsed: Sequence[_ParsedParagraph],
    start_idx: int,
    view: _SummaryConfigView,
) -> int:
    li_blocks: list[str] = []
    idx = start_idx
    while idx < len(parsed) and parsed[idx].plain_text and parsed[idx].is_bullet:
        li_inner = _render_inline_entry(parsed[idx], view, is_bullet=True)
        if li_inner:
            li_blocks.append(render_bullet_item_html(view.style_cfg, li_inner))
        idx += 1
    if li_blocks:
        items.append(render_bullet_list_html(view.style_cfg, li_blocks))
    return idx


def _render_summary_blocks(
    parsed: Sequence[_ParsedParagraph], view: _SummaryConfigView
) -> list[str]:
    next_bullets = _compute_next_bullets(parsed)
    headings = [
        _is_summary_heading(entry, next_bullet=next_bullets[i], view=view)
        for i, entry in enumerate(parsed)
    ]
    items: list[str] = []
    idx = 0
    while idx < len(parsed):
        entry = parsed[idx]
        if not entry.plain_text:
            idx += 1
        elif headings[idx]:
            _append_heading(items, entry, view)
            idx += 1
        elif entry.is_bullet:
            idx = _append_bullet_group(items, parsed, idx, view)
        else:
            inner = _render_inline_entry(entry, view, is_bullet=False)
            if inner:
                items.append(f"<p>{inner}</p>")
            idx += 1
    return items


def _load_summary_parts(
    docx_path: Path, *, package: DocxPackage | None = None
) -> (
    tuple[
        ET.Element,
        str,
        tuple[ET.Element, str] | None,
        tuple[ET.Element, str] | None,
    ]
    | None
):
    pkg = package if package is not None else open_docx_package(docx_path)
    if pkg is None:
        return None
    doc_part = pkg.document_part()
    if doc_part is None or pkg.styles_parse_error or pkg.numbering_parse_error:
        return None
    return (
        doc_part[0],
        doc_part[1],
        pkg.styles_part(),
        pkg.numbering_part(),
    )


def _units_from_summary_sdt(
    matched: _MatchedSummarySdt, doc_ns: str
) -> list[ParagraphUnit]:
    units = list(
        iter_paragraph_units(
            matched.content,
            doc_ns,
            tbl_style_id=matched.tbl_style_id,
            in_table=matched.in_table,
        )
    )
    if not units and matched.enclosing_para is not None:
        return [
            ParagraphUnit(
                matched.enclosing_para,
                matched.content,
                matched.tbl_style_id,
                matched.in_table,
            )
        ]
    return units


@dataclass(frozen=True, slots=True)
class _TargetScope:
    page1_bookmark: str | None = None
    page1_para_count: int | None = None


def _extract_target_leaves(
    doc_part: tuple[ET.Element, str],
    resolver: DocxStyleResolver,
    view: _SummaryConfigView,
    scope: _TargetScope,
) -> tuple[
    list[tuple[ET.Element, tuple[FormatLeaf, ...]]] | None,
    bool,
    SummaryExtractResult | None,
]:
    doc_root, doc_ns = doc_part
    body = doc_root.find(w_tag("body", doc_ns))
    if body is None:
        return (
            None,
            False,
            SummaryExtractResult(SummaryExtractStatus.ABSENT, reason="no_body"),
        )
    if scope.page1_bookmark is not None:
        return (
            collect_bookmarked_sequence_leaves(
                body, doc_ns, scope.page1_bookmark, resolver
            ),
            True,
            None,
        )
    if scope.page1_para_count is not None:
        units = list(iter_paragraph_units(body, doc_ns))[
            : max(0, scope.page1_para_count)
        ]
        return collect_sequence_leaves(units, doc_ns, resolver), True, None
    matched = _find_summary_sdt(doc_root, doc_ns, view)
    if matched is not None:
        units = _units_from_summary_sdt(matched, doc_ns)
        return collect_sequence_leaves(units, doc_ns, resolver), False, None
    if view.fallback_to_first_page:
        units = explicit_cover_units(body, doc_ns)
        if units:
            return collect_sequence_leaves(units, doc_ns, resolver), True, None
    status = (
        SummaryExtractStatus.NEEDS_NATIVE
        if view.fallback_to_first_page
        else SummaryExtractStatus.ABSENT
    )
    return None, False, SummaryExtractResult(status, reason="no_summary_control")


def _render_selection(
    selected: Sequence[_ParsedParagraph], view: _SummaryConfigView
) -> SummaryExtractResult:
    items = _render_summary_blocks(selected, view)
    if not items:
        return SummaryExtractResult(SummaryExtractStatus.ABSENT, reason="empty_summary")
    return SummaryExtractResult(
        SummaryExtractStatus.EXTRACTED,
        html=wrap_summary_document(view.out_cfg, "\n".join(items)),
    )


def _render_page1(
    seq: Sequence[tuple[ET.Element, tuple[FormatLeaf, ...]]],
    resolver: DocxStyleResolver,
    view: _SummaryConfigView,
    scope: _TargetScope,
    doc_ns: str,
) -> SummaryExtractResult:
    parsed = []
    for p, leaves in seq:
        if is_page_separator(p, doc_ns):
            break
        parsed.append(_build_parsed_paragraph(p, leaves, resolver, view))
    selected = _slice_page1_paragraphs(parsed, view, scope)
    if not selected and scope == _TargetScope():
        return SummaryExtractResult(
            SummaryExtractStatus.NEEDS_NATIVE, reason="no_summary_control"
        )
    return _render_selection(selected, view)


def extract_docx_summary(
    docx_path: Path,
    cfg: Mapping[str, object],
    *,
    page1_bookmark: str | None = None,
    page1_para_count: int | None = None,
    package: DocxPackage | None = None,
) -> SummaryExtractResult:
    """Extract summary HTML directly from `.docx` OOXML with Word COM formatting parity."""
    if package is None and docx_path.suffix.lower() != ".docx":
        return SummaryExtractResult(
            SummaryExtractStatus.NEEDS_NATIVE, reason="not_docx"
        )
    parts = _load_summary_parts(docx_path, package=package)
    if parts is None:
        return SummaryExtractResult(
            SummaryExtractStatus.NEEDS_NATIVE, reason="unreadable_docx"
        )
    doc_root, doc_ns, styles_part, num_part = parts
    view = _parse_summary_config(cfg)
    resolver = DocxStyleResolver(doc_ns, styles_part, num_part)
    scope = _TargetScope(page1_bookmark, page1_para_count)
    try:
        seq, needs_slice, early = _extract_target_leaves(
            (doc_root, doc_ns),
            resolver,
            view,
            scope,
        )
    except IncompleteFieldError as exc:
        return SummaryExtractResult(SummaryExtractStatus.NEEDS_NATIVE, reason=str(exc))
    if early is not None:
        return early
    assert seq is not None  # noqa: S101 - guaranteed when early is None
    if needs_slice:
        return _render_page1(seq, resolver, view, scope, doc_ns)
    return _render_selection(
        [_build_parsed_paragraph(p, leaves, resolver, view) for p, leaves in seq],
        view,
    )
