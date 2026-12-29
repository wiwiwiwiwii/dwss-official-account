"""OOXML .docx cover title extraction matching Word COM ContentControl precedence."""

from __future__ import annotations

import re
from collections.abc import Iterator
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.docx_captions import (
    MC_ALTERNATE,
    MC_CHOICE,
    MC_FALLBACK,
    MC_NS,
    advance_field_stack_tolerant,
    iter_mc_children,
    parse_ooxml_bool,
    should_skip_final_node,
    w_tag,
)
from report_to_wechat.adapters.ooxml.docx_package import DocxPackage, open_docx_package

__all__ = [
    "MC_ALTERNATE",
    "MC_CHOICE",
    "MC_FALLBACK",
    "MC_NS",
    "final_view_text",
    "iter_mc_children",
    "read_docx_title_fields",
]

_FALLBACK_TITLE_ALIASES: frozenset[str] = frozenset({"报告标题", "报告名称", "标题"})
_MATCHED_CONTROL_TAGS: frozenset[str] = frozenset(
    {
        "Indicator_SecondTitle",
        "Indicator_ReportTitle",
        "BDCONTENTCONTROL_AUTO_SAVE_SubTitle",
    }
)
_MATCHED_CONTROL_ALIASES: frozenset[str] = frozenset(
    {"主标题", *_FALLBACK_TITLE_ALIASES}
)
_TITLE_STYLES: frozenset[str] = frozenset(
    {"Title", "标题", "【首页】标题", "【首页】报告标题"}
)


def _plain_title(value: object) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[\x00-\x1f]", " ", str(value or ""))).strip()


def _skipped_text_tags(ns: str) -> frozenset[str]:
    return frozenset(
        (
            w_tag("del", ns),
            w_tag("moveFrom", ns),
            w_tag("instrText", ns),
            w_tag("delText", ns),
            w_tag("commentReference", ns),
            w_tag("commentRangeStart", ns),
            w_tag("commentRangeEnd", ns),
            w_tag("pPr", ns),
            w_tag("rPr", ns),
            w_tag("sdtPr", ns),
        )
    )


def _static_leaf_map(ns: str) -> dict[str, str]:
    return {
        w_tag("tab", ns): "\t",
        w_tag("br", ns): " ",
        w_tag("cr", ns): " ",
        w_tag("noBreakHyphen", ns): "-",
    }


@dataclass(slots=True)
class _TextWalkState:
    ns: str
    skipped: frozenset[str]
    field_stack: list[str]
    chunks: list[str] = field(default_factory=list)
    stop_on_page_break: bool = False
    hit_page_break: bool = False
    t_tag: str = ""
    fld_char_tag: str = ""
    fld_type_attr: str = ""
    last_page_break_tag: str = ""
    br_tag: str = ""
    type_attr: str = ""
    static_leaves: dict[str, str] = field(default_factory=dict)

    def __post_init__(self) -> None:
        ns = self.ns
        self.t_tag = w_tag("t", ns)
        self.fld_char_tag = w_tag("fldChar", ns)
        self.fld_type_attr = w_tag("fldCharType", ns)
        self.last_page_break_tag = w_tag("lastRenderedPageBreak", ns)
        self.br_tag = w_tag("br", ns)
        self.type_attr = w_tag("type", ns)
        self.static_leaves = _static_leaf_map(ns)


def _is_inline_page_break(node: ET.Element, state: _TextWalkState) -> bool:
    tag = node.tag
    return tag == state.last_page_break_tag or (
        tag == state.br_tag and node.get(state.type_attr) == "page"
    )


def _emit_leaf_token(node: ET.Element, state: _TextWalkState) -> bool:
    tag = node.tag
    if tag == state.fld_char_tag:
        advance_field_stack_tolerant(
            state.field_stack, node.get(state.fld_type_attr) or ""
        )
        return True
    if state.stop_on_page_break and _is_inline_page_break(node, state):
        state.hit_page_break = True
        return True
    token = (node.text or "") if tag == state.t_tag else state.static_leaves.get(tag)
    if token is None:
        return False
    if token and "instr" not in state.field_stack:
        state.chunks.append(token)
    return True


def _walk_final_text(element: ET.Element, state: _TextWalkState) -> None:
    stack: list[ET.Element] = list(reversed(list(iter_mc_children(element))))
    while stack:
        node = stack.pop()
        if should_skip_final_node(node, state.ns, state.skipped):
            continue
        if _emit_leaf_token(node, state):
            if state.hit_page_break:
                return
            continue
        children = list(iter_mc_children(node))
        if children:
            stack.extend(reversed(children))


def final_view_text(
    element: ET.Element,
    ns: str,
    *,
    field_stack: list[str] | None = None,
) -> str:
    """Collect final-view text keeping `w:ins`, skipping `w:del`/placeholders/nested field instr."""
    stack = [] if field_stack is None else field_stack
    state = _TextWalkState(ns=ns, skipped=_skipped_text_tags(ns), field_stack=stack)
    _walk_final_text(element, state)
    return "".join(state.chunks)


def _iter_sdts_final(node: ET.Element, ns: str) -> Iterator[ET.Element]:
    sdt_tag = w_tag("sdt", ns)
    del_tags = frozenset((w_tag("del", ns), w_tag("moveFrom", ns)))

    def walk(current: ET.Element) -> Iterator[ET.Element]:
        for child in iter_mc_children(current):
            if should_skip_final_node(child, ns, del_tags):
                continue
            if child.tag == sdt_tag:
                yield child
            yield from walk(child)

    yield from walk(node)


def _record_control_title(
    slots: dict[str, str],
    tag: str,
    alias: str,
    title: str,
) -> None:
    if not title:
        return
    if tag == "Indicator_SecondTitle":
        slots.setdefault("main", title)
    elif tag == "Indicator_ReportTitle":
        slots.setdefault("sub", title)
    elif alias == "主标题":
        slots.setdefault("fallback_main", title)
    elif alias in _FALLBACK_TITLE_ALIASES:
        slots.setdefault("fallback_sub", title)
    elif tag == "BDCONTENTCONTROL_AUTO_SAVE_SubTitle":
        slots.setdefault("legacy_sub", title)


def _sdt_tag_and_alias(
    props: ET.Element, val_attr: str, tag_tag: str, alias_tag: str
) -> tuple[str, str]:
    tag_el = props.find(tag_tag)
    alias_el = props.find(alias_tag)
    tag = _plain_title(tag_el.get(val_attr) if tag_el is not None else "")
    alias = _plain_title(alias_el.get(val_attr) if alias_el is not None else "")
    return tag, alias


def _read_control_titles(doc_root: ET.Element, ns: str) -> tuple[str, str]:
    slots: dict[str, str] = {}
    val_attr = w_tag("val", ns)
    pr_tag, content_tag = w_tag("sdtPr", ns), w_tag("sdtContent", ns)
    tag_tag, alias_tag = w_tag("tag", ns), w_tag("alias", ns)
    for sdt in _iter_sdts_final(doc_root, ns):
        props = sdt.find(pr_tag)
        if props is None:
            continue
        tag, alias = _sdt_tag_and_alias(props, val_attr, tag_tag, alias_tag)
        if tag not in _MATCHED_CONTROL_TAGS and alias not in _MATCHED_CONTROL_ALIASES:
            continue
        content = sdt.find(content_tag)
        if content is not None:
            _record_control_title(
                slots, tag, alias, _plain_title(final_view_text(content, ns))
            )
    main_title = slots.get("main") or slots.get("fallback_main", "")
    subtitle = (
        slots.get("sub") or slots.get("fallback_sub") or slots.get("legacy_sub", "")
    )
    return main_title, subtitle


def _style_title_id(style: ET.Element, ns: str) -> str | None:
    stype = (style.get(w_tag("type", ns)) or "paragraph").strip().lower()
    if stype != "paragraph":
        return None
    sid = style.get(w_tag("styleId", ns)) or ""
    name_el = style.find(w_tag("name", ns))
    sname = _plain_title(name_el.get(w_tag("val", ns)) if name_el is not None else "")
    return sid if sid and (sname in _TITLE_STYLES or sid in _TITLE_STYLES) else None


def _style_title_ids(styles_root: ET.Element | None, ns: str | None) -> set[str]:
    ids: set[str] = set(_TITLE_STYLES)
    if styles_root is None or ns is None:
        return ids
    for style in styles_root.findall(w_tag("style", ns)):
        matched = _style_title_id(style, ns)
        if matched:
            ids.add(matched)
    return ids


def _paragraph_style_matches(
    para: ET.Element, doc_ns: str, title_style_ids: set[str]
) -> tuple[bool, ET.Element | None]:
    ppr = para.find(w_tag("pPr", doc_ns))
    pstyle = ppr.find(w_tag("pStyle", doc_ns)) if ppr is not None else None
    sid = pstyle.get(w_tag("val", doc_ns)) if pstyle is not None else ""
    return sid in title_style_ids, ppr


def _has_page_break_before(ppr: ET.Element | None, ns: str) -> bool:
    if ppr is None:
        return False
    return bool(parse_ooxml_bool(ppr.find(w_tag("pageBreakBefore", ns)), ns))


def _iter_final_paragraphs(node: ET.Element, ns: str) -> Iterator[ET.Element]:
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
class _BookmarkedTitleWalker:
    ns: str
    bookmark_name: str
    title_style_ids: set[str]
    main_title: str
    target_id: str | None = None
    active: bool = False
    done: bool = False
    field_stack: list[str] = field(default_factory=list)
    found_title: str = ""
    _p_tag: str = ""
    _t_tag: str = ""
    _bm_start_tag: str = ""
    _bm_end_tag: str = ""
    _name_attr: str = ""
    _id_attr: str = ""
    _fld_char_tag: str = ""
    _fld_type_attr: str = ""
    _skipped_text: frozenset[str] = field(default_factory=frozenset)
    _skipped_para: frozenset[str] = field(default_factory=frozenset)
    _static_leaves: dict[str, str] = field(default_factory=dict)

    def __post_init__(self) -> None:
        ns = self.ns
        self._p_tag = w_tag("p", ns)
        self._t_tag = w_tag("t", ns)
        self._bm_start_tag = w_tag("bookmarkStart", ns)
        self._bm_end_tag = w_tag("bookmarkEnd", ns)
        self._name_attr = w_tag("name", ns)
        self._id_attr = w_tag("id", ns)
        self._fld_char_tag = w_tag("fldChar", ns)
        self._fld_type_attr = w_tag("fldCharType", ns)
        self._skipped_text = _skipped_text_tags(ns)
        self._skipped_para = frozenset(
            (w_tag("del", ns), w_tag("moveFrom", ns), w_tag("txbxContent", ns))
        )
        self._static_leaves = _static_leaf_map(ns)

    def _consume_bookmark(self, child: ET.Element) -> bool:
        if child.tag == self._bm_start_tag:
            if child.get(self._name_attr) == self.bookmark_name:
                self.target_id, self.active = child.get(self._id_attr), True
            return True
        if child.tag == self._bm_end_tag:
            if self.active and child.get(self._id_attr) == self.target_id:
                self.active, self.done = False, True
            return True
        return False

    def _append_token(self, node: ET.Element, chunks: list[str]) -> bool:
        if "instr" in self.field_stack:
            return False
        if node.tag == self._t_tag:
            if node.text:
                chunks.append(node.text)
            return True
        static = self._static_leaves.get(node.tag)
        if static is not None:
            chunks.append(static)
            return True
        return False

    def _walk_para_text(self, node: ET.Element, chunks: list[str]) -> None:
        for child in iter_mc_children(node):
            if self.done:
                return
            if should_skip_final_node(
                child, self.ns, self._skipped_text
            ) or self._consume_bookmark(child):
                continue
            if child.tag == self._fld_char_tag:
                advance_field_stack_tolerant(
                    self.field_stack, child.get(self._fld_type_attr) or ""
                )
                continue
            if self.active and self._append_token(child, chunks):
                continue
            self._walk_para_text(child, chunks)

    def _check_para(self, para: ET.Element) -> None:
        chunks: list[str] = []
        self._walk_para_text(para, chunks)
        matches, _ = _paragraph_style_matches(para, self.ns, self.title_style_ids)
        if matches:
            title = _plain_title("".join(chunks))
            if title and title != self.main_title:
                self.found_title = title

    def walk(self, node: ET.Element) -> None:
        for child in iter_mc_children(node):
            if self.done or self.found_title:
                return
            if should_skip_final_node(
                child, self.ns, self._skipped_para
            ) or self._consume_bookmark(child):
                continue
            if child.tag == self._p_tag:
                self._check_para(child)
                continue
            self.walk(child)


def _read_first_page_fallback(
    body: ET.Element,
    doc_ns: str,
    title_style_ids: set[str],
    main_title: str,
) -> str:
    skipped = _skipped_text_tags(doc_ns)
    field_stack: list[str] = []
    sect_pr_tag = w_tag("sectPr", doc_ns)
    for idx, para in enumerate(_iter_final_paragraphs(body, doc_ns)):
        matches, ppr = _paragraph_style_matches(para, doc_ns, title_style_ids)
        if idx > 0 and _has_page_break_before(ppr, doc_ns):
            break
        state = _TextWalkState(
            ns=doc_ns, skipped=skipped, field_stack=field_stack, stop_on_page_break=True
        )
        _walk_final_text(para, state)
        if matches:
            title = _plain_title("".join(state.chunks))
            if title and title != main_title:
                return title
        if state.hit_page_break or (
            ppr is not None and ppr.find(sect_pr_tag) is not None
        ):
            break
    return ""


def _read_first_page_title(
    doc_root: ET.Element,
    doc_ns: str,
    title_style_ids: set[str],
    main_title: str,
    *,
    page1_bookmark: str | None = None,
) -> str:
    body = doc_root.find(w_tag("body", doc_ns))
    if body is None:
        return ""
    if page1_bookmark is not None:
        walker = _BookmarkedTitleWalker(
            doc_ns, page1_bookmark, title_style_ids, main_title
        )
        walker.walk(body)
        if walker.target_id is not None:
            return walker.found_title
    return _read_first_page_fallback(body, doc_ns, title_style_ids, main_title)


def _read_title_fields_from_package(
    package: DocxPackage,
    *,
    page1_bookmark: str | None = None,
) -> tuple[str, str]:
    doc_part = package.document_part()
    if doc_part is None:
        return ("", "")
    doc_root, doc_ns = doc_part
    main_title, subtitle = _read_control_titles(doc_root, doc_ns)
    if subtitle:
        return main_title, subtitle
    if package.styles_parse_error:
        return ("", "")
    styles_part = package.styles_part()
    styles_root, styles_ns = styles_part if styles_part is not None else (None, None)
    title_ids = _style_title_ids(styles_root, styles_ns)
    return main_title, _read_first_page_title(
        doc_root,
        doc_ns,
        title_ids,
        main_title,
        page1_bookmark=page1_bookmark,
    )


def read_docx_title_fields(
    docx_path: Path,
    *,
    page1_bookmark: str | None = None,
    package: DocxPackage | None = None,
) -> tuple[str, str]:
    """Read `(main_title, subtitle)` from `.docx` ContentControls or page-1 title style."""
    pkg = package if package is not None else open_docx_package(docx_path)
    if pkg is None:
        return ("", "")
    return _read_title_fields_from_package(pkg, page1_bookmark=page1_bookmark)
