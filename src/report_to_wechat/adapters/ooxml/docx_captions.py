"""OOXML .docx body-paragraph and auto-numbered caption extraction for self-checks."""

from __future__ import annotations

import re
from collections.abc import Iterator
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.docx_package import (
    STRICT_WORD_NS as STRICT_WORD_NS,
    WORD_NS as WORD_NS,
    DocxPackage,
    open_docx_package,
    resolve_word_ns as resolve_word_ns,
)
from report_to_wechat.domain.self_check import CaptionNumbers
from report_to_wechat.domain.wechat_style import CAPTION_RE, LEVEL_CAPTION_RE, SOURCE_RE

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
MC_ALTERNATE = f"{{{MC_NS}}}AlternateContent"
MC_CHOICE = f"{{{MC_NS}}}Choice"
MC_FALLBACK = f"{{{MC_NS}}}Fallback"
_FALSE_BOOL_TOKENS = frozenset(("0", "false", "off"))
_TOC_GALLERY_MARKERS = ("Contents", "Figures", "Tables")
_EXCLUDED_SDT_TAGS = frozenset(("Indicator_SecondTitle", "Indicator_ReportTitle"))
_EXCLUDED_SDT_SUMMARY = ("报告摘要", "AUTO_SAVE_Summary")


def parse_ooxml_bool(element: ET.Element | None, ns: str = WORD_NS) -> bool | None:
    """Parse an OOXML ST_OnOff element (`<w:b/>`, `w:val="0"|"false"|"off"` -> False)."""
    if element is None:
        return None
    raw = element.get(w_tag("val", ns))
    if raw is None:
        return True
    return raw.strip().lower() not in _FALSE_BOOL_TOKENS


def is_showing_placeholder(props: ET.Element | None, ns: str = WORD_NS) -> bool:
    """Return True iff `<w:sdtPr>` carries an active `<w:showingPlcHdr>` boolean."""
    if props is None:
        return False
    return bool(parse_ooxml_bool(props.find(w_tag("showingPlcHdr", ns)), ns))


def is_deleted_table_row(element: ET.Element, ns: str = WORD_NS) -> bool:
    """Return True iff `element` is a `<w:tr>` marked deleted via `<w:trPr><w:del/>`."""
    if element.tag != w_tag("tr", ns):
        return False
    tr_pr = element.find(w_tag("trPr", ns))
    return tr_pr is not None and tr_pr.find(w_tag("del", ns)) is not None


def iter_mc_children(node: ET.Element) -> Iterator[ET.Element]:
    """Yield children resolving `mc:AlternateContent` to `mc:Choice` (or `mc:Fallback`)."""
    for child in node:
        if child.tag != MC_ALTERNATE:
            yield child
            continue
        choice = child.find(MC_CHOICE)
        branch = choice if choice is not None else child.find(MC_FALLBACK)
        if branch is not None:
            yield from branch


def advance_field_stack_tolerant(field_stack: list[str], fld_type: str) -> None:
    """Update a complex-field phase stack tolerantly (`begin` -> `instr`, `separate` -> `result`, `end` -> pop)."""
    kind = fld_type.strip().lower()
    if kind == "begin":
        field_stack.append("instr")
    elif kind == "separate" and field_stack:
        field_stack[-1] = "result"
    elif kind == "end" and field_stack:
        field_stack.pop()


def w_tag(name: str, ns: str = WORD_NS) -> str:
    """Return Clark-notation WordprocessingML tag name for `ns`."""
    return f"{{{ns}}}{name}"


def w_val(element: ET.Element | None, path: str, ns: str = WORD_NS) -> str | None:
    """Read `w:val` attribute from child matching `path`, or None."""
    if element is None:
        return None
    found = element.find(path)
    return found.get(w_tag("val", ns)) if found is not None else None


def should_skip_final_node(
    node: ET.Element,
    ns: str,
    skipped: frozenset[str] | set[str],
) -> bool:
    """Return True when `node` should be pruned in final-view traversal."""
    if node.tag in skipped or is_deleted_table_row(node, ns):
        return True
    if node.tag == w_tag("sdt", ns):
        return is_showing_placeholder(node.find(w_tag("sdtPr", ns)), ns)
    return False


def xml_visible_text(
    element: ET.Element,
    ns: str = WORD_NS,
    *,
    skip_textboxes: bool = False,
) -> str:
    """Collect final-view `<w:t>` text (keeps `w:ins`, skips `w:del`/`moveFrom`/nested field instr/placeholders)."""
    skipped = {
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
    }
    if skip_textboxes:
        skipped.add(w_tag("txbxContent", ns))
    t_tag = w_tag("t", ns)
    fld_char_tag, fld_type_attr = w_tag("fldChar", ns), w_tag("fldCharType", ns)
    texts: list[str] = []
    field_stack: list[str] = []
    stack: list[ET.Element] = list(reversed(list(iter_mc_children(element))))
    while stack:
        node = stack.pop()
        if should_skip_final_node(node, ns, skipped):
            continue
        if node.tag == fld_char_tag:
            advance_field_stack_tolerant(field_stack, node.get(fld_type_attr) or "")
            continue
        if node.tag == t_tag and node.text and "instr" not in field_stack:
            texts.append(node.text)
            continue
        children = list(iter_mc_children(node))
        if children:
            stack.extend(reversed(children))
    return "".join(texts)


def _is_toc_link_paragraph(paragraph: ET.Element, ns: str) -> bool:
    anchor_attr = w_tag("anchor", ns)
    return any(
        (link.get(anchor_attr) or "").startswith("_Toc")
        for link in paragraph.iter(w_tag("hyperlink", ns))
    )


def _is_toc_control(element: ET.Element, ns: str) -> bool:
    if element.tag != w_tag("sdt", ns):
        return False
    gallery = w_val(
        element,
        f"{w_tag('sdtPr', ns)}/{w_tag('docPartObj', ns)}/{w_tag('docPartGallery', ns)}",
        ns,
    )
    if gallery and any(marker in gallery for marker in _TOC_GALLERY_MARKERS):
        return True
    if _is_toc_link_paragraph(element, ns):
        return True
    return any(
        (code.text or "").strip().upper().startswith("TOC")
        for code in element.iter(w_tag("instrText", ns))
    )


def _is_excluded_sdt(element: ET.Element, ns: str) -> bool:
    if _is_toc_control(element, ns):
        return True
    props = element.find(w_tag("sdtPr", ns))
    if props is None:
        return False
    if is_showing_placeholder(props, ns):
        return True
    val_attr = w_tag("val", ns)
    tag_el = props.find(w_tag("tag", ns))
    tag_val = tag_el.get(val_attr) if tag_el is not None else ""
    if tag_val in _EXCLUDED_SDT_TAGS:
        return True
    alias_el = props.find(w_tag("alias", ns))
    alias_val = alias_el.get(val_attr) if alias_el is not None else ""
    label = f"{alias_val} {tag_val}"
    return any(marker in label for marker in _EXCLUDED_SDT_SUMMARY)


def has_section_break(element: ET.Element, ns: str) -> bool:
    """Return whether a paragraph ends a Word section."""
    if element.tag != w_tag("p", ns):
        return False
    return element.find(f"{w_tag('pPr', ns)}/{w_tag('sectPr', ns)}") is not None


def _cover_paragraph_ids(body: ET.Element, ns: str) -> set[int]:
    top = list(body)
    first_break = next(
        (i for i, el in enumerate(top) if has_section_break(el, ns)), None
    )
    first_toc = next((i for i, el in enumerate(top) if _is_toc_control(el, ns)), None)
    if first_break is None or first_toc is None or first_toc < first_break:
        return set()
    p_tag = w_tag("p", ns)
    return {id(para) for el in top[: first_break + 1] for para in el.iter(p_tag)}


def _parse_int_value(raw: str | None, *, default: int | None = None) -> int:
    if raw is None or raw == "":
        if default is not None:
            return default
        raise ValueError("missing numbering integer")
    return int(raw)


class _CaptionNumbering:
    """Resolve auto-numbered caption counters from `styles.xml` and `numbering.xml`."""

    def __init__(
        self,
        doc_ns: str,
        styles: tuple[ET.Element, str] | None,
        numbering: tuple[ET.Element, str] | None,
    ) -> None:
        self._doc_ns = doc_ns
        self._style_num: dict[str, tuple[str | None, str | None]] = {}
        self._style_based: dict[str, str] = {}
        self._levels: dict[tuple[str | None, str | None], tuple[str, int]] = {}
        self._abstract_of: dict[str, str | None] = {}
        self._start_override: dict[tuple[str, str], int] = {}
        self._counters: dict[tuple[str, str], int] = {}
        if styles is not None:
            self._load_styles(*styles)
        if numbering is not None:
            self._load_abstract_nums(*numbering)
            self._load_nums(*numbering)

    def _load_styles(self, styles: ET.Element, ns: str) -> None:
        num_pr_path = f"{w_tag('pPr', ns)}/{w_tag('numPr', ns)}"
        for style in styles.iter(w_tag("style", ns)):
            style_id = style.get(w_tag("styleId", ns))
            if not style_id:
                continue
            num_pr = style.find(num_pr_path)
            if num_pr is not None:
                self._style_num[style_id] = (
                    w_val(num_pr, w_tag("numId", ns), ns),
                    w_val(num_pr, w_tag("ilvl", ns), ns),
                )
            based = w_val(style, w_tag("basedOn", ns), ns)
            if based:
                self._style_based[style_id] = based

    def _load_abstract_nums(self, numbering: ET.Element, ns: str) -> None:
        for abstract in numbering.iter(w_tag("abstractNum", ns)):
            abs_id = abstract.get(w_tag("abstractNumId", ns))
            for lvl in abstract.findall(w_tag("lvl", ns)):
                raw_text = w_val(lvl, w_tag("lvlText", ns), ns) or ""
                match = LEVEL_CAPTION_RE.match(raw_text)
                if match is not None:
                    start = _parse_int_value(
                        w_val(lvl, w_tag("start", ns), ns), default=1
                    )
                    self._levels[(abs_id, lvl.get(w_tag("ilvl", ns)))] = (
                        match.group(1),
                        start,
                    )

    def _load_nums(self, numbering: ET.Element, ns: str) -> None:
        for num in numbering.iter(w_tag("num", ns)):
            num_id = num.get(w_tag("numId", ns))
            if not num_id:
                continue
            self._abstract_of[num_id] = w_val(num, w_tag("abstractNumId", ns), ns)
            for override in num.findall(w_tag("lvlOverride", ns)):
                start_val = w_val(override, w_tag("startOverride", ns), ns)
                ilvl = override.get(w_tag("ilvl", ns))
                if start_val is not None and ilvl is not None:
                    self._start_override[(num_id, ilvl)] = _parse_int_value(start_val)

    def _num_pr(self, paragraph: ET.Element) -> tuple[str, str] | None:
        ns = self._doc_ns
        props = paragraph.find(w_tag("pPr", ns))
        num_pr = props.find(w_tag("numPr", ns)) if props is not None else None
        num_id = w_val(num_pr, w_tag("numId", ns), ns)
        level = w_val(num_pr, w_tag("ilvl", ns), ns)
        style = w_val(props, w_tag("pStyle", ns), ns)
        for _ in range(20):
            if (num_id is not None and level is not None) or not style:
                break
            style_id, style_level = self._style_num.get(style, (None, None))
            num_id = num_id if num_id is not None else style_id
            level = level if level is not None else style_level
            style = self._style_based.get(style)
        return (num_id, level or "0") if num_id is not None else None

    def take(self, paragraph: ET.Element) -> tuple[str, int] | None:
        num = self._num_pr(paragraph)
        if num is None or num[0] == "0" or num[0] not in self._abstract_of:
            return None
        level_key = (self._abstract_of[num[0]], num[1])
        if level_key not in self._levels:
            return None
        kind, start = self._levels[level_key]
        if num not in self._counters:
            self._counters[num] = self._start_override.get(num, start)
        else:
            self._counters[num] += 1
        return kind, self._counters[num]

    def _shares_table_numbering(self, paras: list[ET.Element]) -> bool:
        num = self._num_pr(paras[0])
        if num is None or any(self._num_pr(p) != num for p in paras[1:]):
            return False
        level = self._levels.get((self._abstract_of.get(num[0]), num[1]))
        return level is not None and level[0] == "表"

    def table_caption_continuations(self, cell: ET.Element) -> list[ET.Element]:
        """Identify the empty numbers and closing fragment of one split table caption."""
        ns = self._doc_ns
        paras = cell.findall(w_tag("p", ns))
        if len(paras) < 3 or _has_media(cell, ns):
            return []
        if not self._shares_table_numbering(paras):
            return []
        nonempty = [p for p in paras if xml_visible_text(p, ns).strip()]
        return paras[1:] if nonempty == [paras[0], paras[-1]] else []


def _has_media(element: ET.Element, ns: str) -> bool:
    return any(
        element.find(f".//{w_tag(tag, ns)}") is not None
        for tag in ("drawing", "pict", "object")
    )


def _empty_template_captions(table: ET.Element, ns: str) -> list[ET.Element]:
    placeholders: list[ET.Element] = []
    for para in table.iter(w_tag("p", ns)):
        text = xml_visible_text(para, ns).strip()
        if not text or SOURCE_RE.match(text):
            continue
        if CAPTION_RE.sub("", text).strip() != "此处录入标题":
            return []
        placeholders.append(para)
    return [] if _has_media(table, ns) else placeholders


def _ignored_caption_ids(
    document: ET.Element, ns: str, numbers: _CaptionNumbering
) -> set[int]:
    body = document.find(w_tag("body", ns))
    ignored = _cover_paragraph_ids(body, ns) if body is not None else set()
    for table in document.iter(w_tag("tbl", ns)):
        ignored.update(id(p) for p in _empty_template_captions(table, ns))
    for cell in document.iter(w_tag("tc", ns)):
        ignored.update(id(p) for p in numbers.table_caption_continuations(cell))
    return ignored


def _walk_paragraphs(node: ET.Element, ns: str) -> Iterator[ET.Element]:
    p_tag = w_tag("p", ns)
    sdt_tag = w_tag("sdt", ns)
    skipped = frozenset((w_tag("del", ns), w_tag("moveFrom", ns)))

    def walk(current: ET.Element) -> Iterator[ET.Element]:
        for child in iter_mc_children(current):
            if child.tag in skipped or is_deleted_table_row(child, ns):
                continue
            if child.tag == sdt_tag and _is_excluded_sdt(child, ns):
                continue
            if child.tag == p_tag:
                yield child
            yield from walk(child)

    yield from walk(node)


def _caption_from_paragraph(
    para: ET.Element,
    numbers: _CaptionNumbering,
    ns: str,
) -> tuple[str, int] | None:
    caption = numbers.take(para)
    if caption is not None:
        return caption
    match = CAPTION_RE.match(xml_visible_text(para, ns))
    return (match.group(1), int(match.group(2))) if match is not None else None


def _parts_from_package(
    package: DocxPackage,
) -> (
    tuple[
        ET.Element,
        str,
        tuple[ET.Element, str] | None,
        tuple[ET.Element, str] | None,
    ]
    | None
):
    doc_part = package.document_part()
    if doc_part is None:
        return None
    styles = package.styles_part()
    if package.styles_present and styles is None:
        return None
    numbering = package.numbering_part()
    if package.numbering_present and numbering is None:
        return None
    return doc_part[0], doc_part[1], styles, numbering


def docx_caption_numbers(
    source: Path, *, package: DocxPackage | None = None
) -> CaptionNumbers | None:
    """Extract expected body figure/table caption numbers from a `.docx`, or None."""
    pkg = package if package is not None else open_docx_package(source)
    if pkg is None:
        return None
    parts = _parts_from_package(pkg)
    if parts is None:
        return None
    document, doc_ns, styles, numbering = parts
    try:
        numbers = _CaptionNumbering(doc_ns, styles, numbering)
    except ValueError:
        return None
    ignored = _ignored_caption_ids(document, doc_ns, numbers)
    figures: set[int] = set()
    tables: set[int] = set()
    for para in _walk_paragraphs(document, doc_ns):
        if _is_toc_link_paragraph(para, doc_ns):
            continue
        caption = _caption_from_paragraph(para, numbers, doc_ns)
        if caption is not None and id(para) not in ignored:
            (figures if caption[0] == "图" else tables).add(caption[1])
    return CaptionNumbers(figures=frozenset(figures), tables=frozenset(tables))


def _unboxed_paragraph_text(paragraph: ET.Element, ns: str) -> str:
    raw = xml_visible_text(paragraph, ns, skip_textboxes=True)
    return re.sub(r"\s+", " ", raw).strip()


def _read_body_element(
    source: Path, *, package: DocxPackage | None = None
) -> tuple[ET.Element, str] | None:
    pkg = package if package is not None else open_docx_package(source)
    if pkg is None:
        return None
    doc_part = pkg.document_part()
    if doc_part is None:
        return None
    document, doc_ns = doc_part
    body = document.find(w_tag("body", doc_ns))
    return (body, doc_ns) if body is not None else None


def docx_body_paragraphs(
    source: Path, *, package: DocxPackage | None = None
) -> tuple[tuple[str, ...], tuple[int, ...]] | None:
    """Extract top-level body paragraph texts and TOC-end indices from `.docx`, or None."""
    loaded = _read_body_element(source, package=package)
    if loaded is None:
        return None
    body, doc_ns = loaded
    paragraphs: list[str] = []
    toc_ends: list[int] = []
    p_tag = w_tag("p", doc_ns)
    for child in body:
        if _is_toc_control(child, doc_ns):
            toc_ends.append(len(paragraphs))
        if child.tag != p_tag or _is_toc_link_paragraph(child, doc_ns):
            continue
        text = _unboxed_paragraph_text(child, doc_ns)
        if text:
            paragraphs.append(text)
    return tuple(paragraphs), tuple(toc_ends)
