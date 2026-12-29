"""OOXML cached TOC field/anchor inspection and final-view table body-heading detection."""

from __future__ import annotations

import re
from collections.abc import Iterator, Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.docx_captions import (
    iter_mc_children,
    should_skip_final_node,
    w_tag,
)
from report_to_wechat.adapters.ooxml.docx_package import DocxPackage, open_docx_package
from report_to_wechat.adapters.ooxml.docx_titles import final_view_text
from report_to_wechat.domain.wechat_style import (
    OutlineHeading,
    TocEntry,
    looks_like_figure_caption,
    normalize_text,
    parse_toc_line,
    parse_toc_style_level,
    select_content_toc,
)

_TOC_INSTR_RE = re.compile(r"^\s*TOC(?:\s|$)", re.IGNORECASE)
_PAGEREF_INSTR_RE = re.compile(r"^\s*PAGEREF\s+(\S+)", re.IGNORECASE)


@dataclass(frozen=True, slots=True)
class TocAnchorEntry:
    """One cached TOC entry (with optional `_Toc*` bookmark anchor) parsed from `word/document.xml`."""

    anchor: str
    text: str
    page: int | None
    level: int = 1


def _style_levels_by_id(
    styles_root: ET.Element | None, styles_ns: str | None
) -> dict[str, int]:
    if styles_root is None or styles_ns is None:
        return {}
    type_attr, id_attr, val_attr = (
        w_tag("type", styles_ns),
        w_tag("styleId", styles_ns),
        w_tag("val", styles_ns),
    )
    name_tag = w_tag("name", styles_ns)
    levels: dict[str, int] = {}
    for style in styles_root.findall(w_tag("style", styles_ns)):
        stype = (style.get(type_attr) or "paragraph").strip().lower()
        if stype != "paragraph":
            continue
        sid = style.get(id_attr) or ""
        name_el = style.find(name_tag)
        sname = (name_el.get(val_attr) if name_el is not None else "") or sid
        if sid:
            levels[sid] = parse_toc_style_level(sname)
    return levels


def _paragraph_toc_level(
    para: ET.Element, doc_ns: str, style_levels: Mapping[str, int]
) -> int:
    ppr = para.find(w_tag("pPr", doc_ns))
    pstyle = ppr.find(w_tag("pStyle", doc_ns)) if ppr is not None else None
    sid = (pstyle.get(w_tag("val", doc_ns)) if pstyle is not None else "") or ""
    if not sid:
        return 1
    return style_levels.get(sid, parse_toc_style_level(sid))


def _load_toc_xml(
    docx_path: Path, *, package: DocxPackage | None = None
) -> tuple[ET.Element, str, dict[str, int]] | None:
    pkg = package if package is not None else open_docx_package(docx_path)
    if pkg is None:
        return None
    doc_part = pkg.document_part()
    if doc_part is None or pkg.styles_parse_error:
        return None
    styles_part = pkg.styles_part()
    styles_root, styles_ns = styles_part if styles_part is not None else (None, None)
    return doc_part[0], doc_part[1], _style_levels_by_id(styles_root, styles_ns)


def _iter_doc_paragraphs(node: ET.Element, ns: str) -> Iterator[ET.Element]:
    p_tag = w_tag("p", ns)
    skipped = frozenset(
        (w_tag("del", ns), w_tag("moveFrom", ns), w_tag("txbxContent", ns))
    )

    def walk(current: ET.Element) -> Iterator[ET.Element]:
        for child in iter_mc_children(current):
            if should_skip_final_node(child, ns, skipped):
                continue
            if child.tag == p_tag:
                yield child
                continue
            yield from walk(child)

    yield from walk(node)


@dataclass(slots=True)
class _FieldFrame:
    phase: str = "instr"
    instr_parts: list[str] = field(default_factory=list)
    is_toc: bool = False
    is_pageref: bool = False
    pageref_anchor: str = ""
    entries: list[TocAnchorEntry] = field(default_factory=list)

    def classify_instruction(self) -> None:
        instr = "".join(self.instr_parts)
        if _TOC_INSTR_RE.match(instr):
            self.is_toc = True
            return
        match = _PAGEREF_INSTR_RE.match(instr)
        if match is not None:
            self.is_pageref = True
            token = match.group(1).strip().strip('"')
            if token.startswith("_Toc"):
                self.pageref_anchor = token


@dataclass(slots=True)
class _ParaScanResult:
    chunks: list[str] = field(default_factory=list)
    pageref_chunks: list[str] = field(default_factory=list)
    anchor: str = ""
    toc_frame: _FieldFrame | None = None


@dataclass(slots=True)
class _TocFieldScanner:
    ns: str
    style_levels: Mapping[str, int]
    stack: list[_FieldFrame] = field(default_factory=list)
    candidates: list[list[TocAnchorEntry]] = field(default_factory=list)
    _t_tag: str = ""
    _instr_text_tag: str = ""
    _hyperlink_tag: str = ""
    _anchor_attr: str = ""
    _fld_char_tag: str = ""
    _fld_type_attr: str = ""
    _skipped: frozenset[str] = field(default_factory=frozenset)
    _static_leaves: dict[str, str] = field(default_factory=dict)

    def __post_init__(self) -> None:
        ns = self.ns
        self._t_tag = w_tag("t", ns)
        self._instr_text_tag = w_tag("instrText", ns)
        self._hyperlink_tag = w_tag("hyperlink", ns)
        self._anchor_attr = w_tag("anchor", ns)
        self._fld_char_tag = w_tag("fldChar", ns)
        self._fld_type_attr = w_tag("fldCharType", ns)
        self._skipped = frozenset(
            (
                w_tag("del", ns),
                w_tag("moveFrom", ns),
                w_tag("delText", ns),
                w_tag("pPr", ns),
                w_tag("rPr", ns),
                w_tag("sdtPr", ns),
                w_tag("txbxContent", ns),
            )
        )
        self._static_leaves = {
            w_tag("tab", ns): "\t",
            w_tag("br", ns): " ",
            w_tag("cr", ns): " ",
            w_tag("noBreakHyphen", ns): "-",
        }

    def _active_toc(self) -> _FieldFrame | None:
        for frame in reversed(self.stack):
            if frame.is_toc and frame.phase == "result":
                return frame
        return None

    def _in_instruction(self) -> bool:
        return any(frame.phase == "instr" for frame in self.stack)

    def _in_pageref_result(self) -> bool:
        return (
            not self._in_instruction()
            and bool(self.stack)
            and self.stack[-1].is_pageref
            and self.stack[-1].phase == "result"
        )

    def _on_field_separate(self, result: _ParaScanResult) -> None:
        if not self.stack:
            return
        top = self.stack[-1]
        top.classify_instruction()
        top.phase = "result"
        if top.is_pageref and top.pageref_anchor and not result.anchor:
            result.anchor = top.pageref_anchor
        if top.is_toc and result.toc_frame is None:
            result.toc_frame = top

    def _on_field_end(self) -> None:
        if not self.stack:
            return
        closed = self.stack.pop()
        if closed.is_toc and closed.entries:
            self.candidates.append(closed.entries)

    def _handle_fld_char(self, fld_type: str, result: _ParaScanResult) -> None:
        kind = fld_type.strip().lower()
        if kind == "begin":
            self.stack.append(_FieldFrame())
        elif kind == "separate":
            self._on_field_separate(result)
        elif kind == "end":
            self._on_field_end()

    def _leaf_token(self, node: ET.Element) -> str | None:
        if node.tag == self._t_tag:
            return node.text or ""
        return self._static_leaves.get(node.tag)

    def _record_visible_token(self, node: ET.Element, result: _ParaScanResult) -> bool:
        token = self._leaf_token(node)
        if self._in_instruction():
            if node.tag == self._instr_text_tag and node.text and self.stack:
                self.stack[-1].instr_parts.append(node.text)
                return True
            return token is not None
        if token is None:
            return False
        if token:
            target = (
                result.pageref_chunks if self._in_pageref_result() else result.chunks
            )
            target.append(token)
        return True

    def _maybe_record_hyperlink(
        self, child: ET.Element, result: _ParaScanResult
    ) -> None:
        if child.tag != self._hyperlink_tag or self._in_instruction():
            return
        anchor = (child.get(self._anchor_attr) or "").strip()
        if anchor.startswith("_Toc") and not result.anchor:
            result.anchor = anchor

    def _walk_para(self, node: ET.Element, result: _ParaScanResult) -> None:
        for child in iter_mc_children(node):
            if should_skip_final_node(child, self.ns, self._skipped):
                continue
            if child.tag == self._fld_char_tag:
                self._handle_fld_char(child.get(self._fld_type_attr) or "", result)
                continue
            self._maybe_record_hyperlink(child, result)
            if self._record_visible_token(child, result):
                continue
            self._walk_para(child, result)

    def scan_paragraph(self, para: ET.Element) -> None:
        result = _ParaScanResult(toc_frame=self._active_toc())
        self._walk_para(para, result)
        toc_frame = result.toc_frame
        if toc_frame is None:
            return
        raw_text = "".join(result.chunks)
        pageref_text = "".join(result.pageref_chunks).strip()
        if pageref_text:
            raw_line = f"{raw_text}\t{pageref_text}"
        else:
            raw_line = raw_text
        level = _paragraph_toc_level(para, self.ns, self.style_levels)
        parsed = parse_toc_line(raw_line, level=level)
        if parsed is not None:
            toc_frame.entries.append(
                TocAnchorEntry(
                    anchor=result.anchor,
                    text=parsed.title,
                    page=parsed.page,
                    level=parsed.level,
                )
            )

    def flush(self) -> list[list[TocAnchorEntry]]:
        for frame in self.stack:
            if frame.is_toc and frame.entries:
                self.candidates.append(frame.entries)
        return self.candidates


def _fallback_hyperlink_candidates(
    body: ET.Element, doc_ns: str, style_levels: Mapping[str, int]
) -> list[list[TocAnchorEntry]]:
    """Fallback for synthetic/flattened docs without TOC complex fields: contiguous `_Toc*` runs."""
    hyperlink_tag, anchor_attr = w_tag("hyperlink", doc_ns), w_tag("anchor", doc_ns)
    groups: list[list[TocAnchorEntry]] = []
    current: list[TocAnchorEntry] = []
    current_is_fig: bool | None = None
    for para in _iter_doc_paragraphs(body, doc_ns):
        level = _paragraph_toc_level(para, doc_ns, style_levels)
        para_entries = _hyperlink_entries_in_para(
            para, doc_ns, level, hyperlink_tag, anchor_attr
        )
        if not para_entries:
            if current:
                groups.append(current)
                current, current_is_fig = [], None
            continue
        for item in para_entries:
            is_fig = looks_like_figure_caption(item.text)
            if current and is_fig != current_is_fig:
                groups.append(current)
                current = []
            current.append(item)
            current_is_fig = is_fig
    if current:
        groups.append(current)
    return groups


def _iter_hyperlinks_mc(
    node: ET.Element, doc_ns: str, hyperlink_tag: str
) -> Iterator[ET.Element]:
    skipped = frozenset(
        (w_tag("del", doc_ns), w_tag("moveFrom", doc_ns), w_tag("txbxContent", doc_ns))
    )

    def walk(current: ET.Element) -> Iterator[ET.Element]:
        for child in iter_mc_children(current):
            if should_skip_final_node(child, doc_ns, skipped):
                continue
            if child.tag == hyperlink_tag:
                yield child
                continue
            yield from walk(child)

    yield from walk(node)


def _hyperlink_entries_in_para(
    para: ET.Element,
    doc_ns: str,
    level: int,
    hyperlink_tag: str,
    anchor_attr: str,
) -> list[TocAnchorEntry]:
    found: list[TocAnchorEntry] = []
    for link in _iter_hyperlinks_mc(para, doc_ns, hyperlink_tag):
        anchor = (link.get(anchor_attr) or "").strip()
        if not anchor.startswith("_Toc"):
            continue
        parsed = parse_toc_line(final_view_text(link, doc_ns), level=level)
        if parsed is not None:
            found.append(
                TocAnchorEntry(
                    anchor=anchor,
                    text=parsed.title,
                    page=parsed.page,
                    level=parsed.level,
                )
            )
    return found


def _read_toc_candidates(
    docx_path: Path, *, package: DocxPackage | None = None
) -> list[list[TocAnchorEntry]]:
    loaded = _load_toc_xml(docx_path, package=package)
    if loaded is None:
        return []
    doc_root, doc_ns, style_levels = loaded
    body = doc_root.find(w_tag("body", doc_ns))
    if body is None:
        return []
    scanner = _TocFieldScanner(doc_ns, style_levels)
    for para in _iter_doc_paragraphs(body, doc_ns):
        scanner.scan_paragraph(para)
    candidates = scanner.flush()
    if candidates:
        return candidates
    return _fallback_hyperlink_candidates(body, doc_ns, style_levels)


def read_docx_toc_anchors(
    docx_path: Path, *, package: DocxPackage | None = None
) -> list[TocAnchorEntry]:
    """Read cached TOC entries (preserving field boundaries) from a `.docx` without launching Word."""
    return [
        entry
        for group in _read_toc_candidates(docx_path, package=package)
        for entry in group
    ]


def select_docx_toc_anchors(
    docx_path: Path,
    outline: Sequence[OutlineHeading],
    *,
    package: DocxPackage | None = None,
) -> tuple[TocAnchorEntry, ...]:
    """Select main content TOC entries (anchored or anchorless) using `select_content_toc`."""
    groups = _read_toc_candidates(docx_path, package=package)
    if not groups:
        return ()
    candidates = [
        [TocEntry(level=e.level, title=e.text, page=e.page) for e in group]
        for group in groups
    ]
    winner = select_content_toc(candidates, outline)
    selected_group = next(
        (
            group
            for group, cand in zip(groups, candidates, strict=True)
            if tuple(cand) == winner
        ),
        (),
    )
    return tuple(
        item for item in selected_group if not looks_like_figure_caption(item.text)
    )


def _target_heading_names(matching_cfg: Mapping[str, object]) -> set[str]:
    names: set[str] = set()
    for level in (1, 2, 3):
        raw = matching_cfg.get(f"heading_level_{level}_style_names")
        if not isinstance(raw, Sequence) or isinstance(raw, (str, bytes)):
            continue
        for item in raw:
            norm = normalize_text(str(item)).lower()
            if norm:
                names.add(norm)
    return names


def _heading_style_ids(
    styles_root: ET.Element,
    styles_ns: str,
    target_names: set[str],
) -> set[str]:
    ids: set[str] = set()
    type_attr = w_tag("type", styles_ns)
    id_attr = w_tag("styleId", styles_ns)
    val_attr = w_tag("val", styles_ns)
    name_tag = w_tag("name", styles_ns)
    for style in styles_root.findall(w_tag("style", styles_ns)):
        stype = (style.get(type_attr) or "paragraph").strip().lower()
        if stype != "paragraph":
            continue
        sid = style.get(id_attr) or ""
        name_el = style.find(name_tag)
        sname = normalize_text(
            (name_el.get(val_attr) if name_el is not None else "") or ""
        ).lower()
        if sid and sname in target_names:
            ids.add(sid)
    return ids


def _walk_table_heading_paras(
    node: ET.Element,
    doc_ns: str,
    *,
    in_table: bool,
) -> Iterator[ET.Element]:
    p_tag, tbl_tag = w_tag("p", doc_ns), w_tag("tbl", doc_ns)
    skipped = frozenset(
        (w_tag("del", doc_ns), w_tag("moveFrom", doc_ns), w_tag("txbxContent", doc_ns))
    )

    def walk(current: ET.Element, *, cur_in_table: bool) -> Iterator[ET.Element]:
        for child in iter_mc_children(current):
            if should_skip_final_node(child, doc_ns, skipped):
                continue
            if child.tag == p_tag:
                if cur_in_table:
                    yield child
                continue
            yield from walk(child, cur_in_table=cur_in_table or child.tag == tbl_tag)

    yield from walk(node, cur_in_table=in_table)


def has_table_headings_from_roots(
    doc_root: ET.Element,
    doc_ns: str,
    styles_root: ET.Element,
    styles_ns: str,
    target_names: set[str],
) -> bool:
    """Return True if any final-view table (including SDT-wrapped) holds a configured body heading."""
    heading_ids = _heading_style_ids(styles_root, styles_ns, target_names)
    body = doc_root.find(w_tag("body", doc_ns))
    if not heading_ids or body is None:
        return False
    ppr_tag, pstyle_tag, val_attr = (
        w_tag("pPr", doc_ns),
        w_tag("pStyle", doc_ns),
        w_tag("val", doc_ns),
    )
    for para in _walk_table_heading_paras(body, doc_ns, in_table=False):
        ppr = para.find(ppr_tag)
        pstyle = ppr.find(pstyle_tag) if ppr is not None else None
        sid = pstyle.get(val_attr) if pstyle is not None else ""
        if sid in heading_ids and normalize_text(final_view_text(para, doc_ns)):
            return True
    return False


def has_docx_body_headings_in_tables(
    docx_path: Path,
    matching_cfg: Mapping[str, object],
    *,
    package: DocxPackage | None = None,
) -> bool:
    """Return True if any final-view `<w:tbl>` (including inside SDTs) contains a body heading."""
    target_names = _target_heading_names(matching_cfg)
    if not target_names:
        return False
    pkg = package if package is not None else open_docx_package(docx_path)
    if pkg is None:
        return False
    doc_part = pkg.document_part()
    styles_part = pkg.styles_part()
    if doc_part is None or styles_part is None:
        return False
    return has_table_headings_from_roots(
        doc_part[0], doc_part[1], styles_part[0], styles_part[1], target_names
    )
