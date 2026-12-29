"""OOXML paragraph, bookmark, inline-SDT, and field-aware formatted run extraction."""

from __future__ import annotations

from collections.abc import Iterator, Sequence
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.docx_captions import (
    has_section_break,
    iter_mc_children,
    should_skip_final_node,
    w_tag,
    w_val,
)
from report_to_wechat.adapters.ooxml.docx_styles import DocxStyleResolver
from report_to_wechat.adapters.ooxml.docx_titles import final_view_text
from report_to_wechat.domain.wechat_style import FormatLeaf


class IncompleteFieldError(ValueError):
    """Raised when a paragraph sequence contains an incomplete or unseparated OOXML field."""


@dataclass(frozen=True, slots=True)
class ParagraphUnit:
    """One `<w:p>` paired with the subtree to extract runs from and table-style context."""

    para: ET.Element
    run_root: ET.Element
    tbl_style_id: str | None = None
    in_table: bool = False


def table_style_id_of(tbl: ET.Element, ns: str) -> str | None:
    """Return `<w:tblPr><w:tblStyle w:val="..."/>` for `<w:tbl>`, or None."""
    tbl_pr = tbl.find(w_tag("tblPr", ns))
    return w_val(tbl_pr, w_tag("tblStyle", ns), ns)


def iter_paragraph_units(
    node: ET.Element,
    ns: str,
    *,
    tbl_style_id: str | None = None,
    in_table: bool = False,
) -> Iterator[ParagraphUnit]:
    """Yield final-view `ParagraphUnit`s inside `node`, skipping revisions, deleted rows, and placeholders."""
    p_tag, tbl_tag = w_tag("p", ns), w_tag("tbl", ns)
    skipped = frozenset(
        (w_tag("txbxContent", ns), w_tag("del", ns), w_tag("moveFrom", ns))
    )

    def walk(
        current: ET.Element,
        cur_tbl_style: str | None,
        *,
        cur_in_table: bool,
    ) -> Iterator[ParagraphUnit]:
        for child in iter_mc_children(current):
            if should_skip_final_node(child, ns, skipped):
                continue
            if child.tag == p_tag:
                yield ParagraphUnit(child, child, cur_tbl_style, cur_in_table)
                continue
            is_tbl = child.tag == tbl_tag
            next_tbl_style = table_style_id_of(child, ns) if is_tbl else cur_tbl_style
            yield from walk(child, next_tbl_style, cur_in_table=cur_in_table or is_tbl)

    yield from walk(node, tbl_style_id, cur_in_table=in_table)


def _advance_field_stack(field_stack: list[str], fld_type: str) -> None:
    kind = fld_type.strip().lower()
    if kind == "begin":
        field_stack.append("instr")
    elif kind == "separate":
        if not field_stack:
            raise IncompleteFieldError("unexpected_separate")
        field_stack[-1] = "result"
    elif kind == "end":
        if not field_stack or field_stack[-1] != "result":
            raise IncompleteFieldError("unseparated_field")
        field_stack.pop()


def is_page_separator(para: ET.Element, ns: str) -> bool:
    """Recognize a standalone manual page break, independent of cached pagination."""
    return any(
        br.get(w_tag("type", ns)) == "page"
        for br in para.findall(f"{w_tag('r', ns)}/{w_tag('br', ns)}")
    ) and not any(t.text and t.text.strip() for t in para.iter(w_tag("t", ns)))


def explicit_cover_units(body: ET.Element, ns: str) -> list[ParagraphUnit]:
    """Use a manual separator or valuation chapter only within the first section."""
    units: list[ParagraphUnit] = []
    for unit in iter_paragraph_units(body, ns):
        if is_page_separator(unit.para, ns):
            return units
        if final_view_text(unit.para, ns).strip() == "一、公司概况":
            return units
        if has_section_break(unit.para, ns):
            return []
        units.append(unit)
    return []


@dataclass(frozen=True, slots=True)
class _RunTagCache:
    r_tag: str
    rpr_tag: str
    fld_char_tag: str
    fld_type_attr: str
    t_tag: str
    tab_tag: str
    hyphen_tag: str
    br_tags: frozenset[str]
    skipped: frozenset[str]

    @classmethod
    def for_ns(cls, ns: str) -> _RunTagCache:
        return cls(
            r_tag=w_tag("r", ns),
            rpr_tag=w_tag("rPr", ns),
            fld_char_tag=w_tag("fldChar", ns),
            fld_type_attr=w_tag("fldCharType", ns),
            t_tag=w_tag("t", ns),
            tab_tag=w_tag("tab", ns),
            hyphen_tag=w_tag("noBreakHyphen", ns),
            br_tags=frozenset((w_tag("br", ns), w_tag("cr", ns))),
            skipped=frozenset(
                (
                    w_tag("pPr", ns),
                    w_tag("del", ns),
                    w_tag("moveFrom", ns),
                    w_tag("txbxContent", ns),
                    w_tag("commentRangeStart", ns),
                    w_tag("commentRangeEnd", ns),
                    w_tag("commentReference", ns),
                    w_tag("sdtPr", ns),
                )
            ),
        )


def _extract_run_text(
    run: ET.Element, tags: _RunTagCache, field_stack: list[str]
) -> str:
    parts: list[str] = []
    for child in iter_mc_children(run):
        tag = child.tag
        if tag == tags.fld_char_tag:
            _advance_field_stack(field_stack, child.get(tags.fld_type_attr) or "")
            continue
        if "instr" in field_stack:
            continue
        if tag == tags.t_tag and child.text:
            parts.append(child.text)
        elif tag == tags.tab_tag:
            parts.append("\t")
        elif tag in tags.br_tags:
            parts.append("\x0b")
        elif tag == tags.hyphen_tag:
            parts.append("-")
    return "".join(parts)


@dataclass(slots=True)
class _BookmarkGate:
    name: str
    target_id: str | None = None
    active: bool = False
    done: bool = False

    def check_marker(self, child: ET.Element, ns: str) -> bool:
        if child.tag == w_tag("bookmarkStart", ns):
            if child.get(w_tag("name", ns)) == self.name:
                self.target_id = child.get(w_tag("id", ns))
                self.active = True
            return True
        if child.tag == w_tag("bookmarkEnd", ns):
            if self.active and child.get(w_tag("id", ns)) == self.target_id:
                self.active = False
                self.done = True
            return True
        return False


@dataclass(slots=True)
class _RunWalker:
    ns: str
    tags: _RunTagCache
    resolver: DocxStyleResolver
    para_base: tuple[bool, bool]
    out: list[FormatLeaf]
    field_stack: list[str]
    bookmark: _BookmarkGate | None = None
    touched_active: bool = False

    def _emit_run(self, run: ET.Element) -> None:
        if self.bookmark is not None and not self.bookmark.active:
            return
        self.touched_active = True
        text = _extract_run_text(run, self.tags, self.field_stack)
        if text:
            key = self.resolver.resolve_run_format(
                run.find(self.tags.rpr_tag), self.para_base
            )
            self.out.append((text, key))

    def walk(self, node: ET.Element) -> None:
        ns, r_tag, skipped = self.ns, self.tags.r_tag, self.tags.skipped
        for child in iter_mc_children(node):
            if self.bookmark is not None and self.bookmark.done:
                return
            if should_skip_final_node(child, ns, skipped):
                continue
            if self.bookmark is not None and self.bookmark.check_marker(child, ns):
                if self.bookmark.active:
                    self.touched_active = True
                continue
            if child.tag == r_tag:
                self._emit_run(child)
                continue
            self.walk(child)


def collect_sequence_leaves(
    units: Sequence[ParagraphUnit],
    ns: str,
    resolver: DocxStyleResolver,
) -> list[tuple[ET.Element, tuple[FormatLeaf, ...]]]:
    """Collect formatted leaves across a sequence of `ParagraphUnit`s with a shared field stack."""
    tags = _RunTagCache.for_ns(ns)
    field_stack: list[str] = []
    results: list[tuple[ET.Element, tuple[FormatLeaf, ...]]] = []
    for unit in units:
        para_base = resolver.paragraph_run_base(
            unit.para, tbl_style_id=unit.tbl_style_id, in_table=unit.in_table
        )
        walker = _RunWalker(ns, tags, resolver, para_base, [], field_stack)
        walker.walk(unit.run_root)
        results.append((unit.para, tuple(walker.out)))
    if field_stack:
        raise IncompleteFieldError("unclosed_field")
    return results


@dataclass(slots=True)
class _BookmarkedLeafCollector:
    ns: str
    tags: _RunTagCache
    resolver: DocxStyleResolver
    gate: _BookmarkGate
    field_stack: list[str] = field(default_factory=list)
    results: list[tuple[ET.Element, tuple[FormatLeaf, ...]]] = field(
        default_factory=list
    )
    _p_tag: str = ""
    _tbl_tag: str = ""
    _skipped: frozenset[str] = field(default_factory=frozenset)

    def __post_init__(self) -> None:
        self._p_tag = w_tag("p", self.ns)
        self._tbl_tag = w_tag("tbl", self.ns)
        self._skipped = frozenset(
            (
                w_tag("txbxContent", self.ns),
                w_tag("del", self.ns),
                w_tag("moveFrom", self.ns),
            )
        )

    def _visit_para(
        self, para: ET.Element, tbl_style_id: str | None, *, in_table: bool
    ) -> None:
        was_active = self.gate.active
        para_base = self.resolver.paragraph_run_base(
            para, tbl_style_id=tbl_style_id, in_table=in_table
        )
        walker = _RunWalker(
            self.ns,
            self.tags,
            self.resolver,
            para_base,
            [],
            self.field_stack,
            self.gate,
        )
        walker.walk(para)
        if was_active or walker.touched_active:
            self.results.append((para, tuple(walker.out)))

    def walk(
        self,
        node: ET.Element,
        *,
        tbl_style_id: str | None = None,
        in_table: bool = False,
    ) -> None:
        for child in iter_mc_children(node):
            if self.gate.done:
                return
            if should_skip_final_node(
                child, self.ns, self._skipped
            ) or self.gate.check_marker(child, self.ns):
                continue
            if child.tag == self._p_tag:
                self._visit_para(child, tbl_style_id, in_table=in_table)
                continue
            is_tbl = child.tag == self._tbl_tag
            next_tbl = table_style_id_of(child, self.ns) if is_tbl else tbl_style_id
            self.walk(child, tbl_style_id=next_tbl, in_table=in_table or is_tbl)


def collect_bookmarked_sequence_leaves(
    body: ET.Element,
    ns: str,
    bookmark_name: str,
    resolver: DocxStyleResolver,
) -> list[tuple[ET.Element, tuple[FormatLeaf, ...]]]:
    """Collect formatted leaves strictly between `bookmarkStart` and `bookmarkEnd`."""
    collector = _BookmarkedLeafCollector(
        ns, _RunTagCache.for_ns(ns), resolver, _BookmarkGate(bookmark_name)
    )
    collector.walk(body)
    if collector.field_stack:
        raise IncompleteFieldError("unclosed_field")
    return collector.results
