"""OOXML .docx inspection: stats, kind detection, parts, and heading outline extraction."""

from __future__ import annotations

import re
import zipfile
from collections.abc import Mapping, Sequence
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.chart_guards import (
    CHART_NS,
    HYPERLINK_TYPE,
    REL_NS,
)
from report_to_wechat.adapters.ooxml.docx_captions import (
    is_deleted_table_row,
    is_showing_placeholder,
    iter_mc_children,
    resolve_word_ns,
    w_tag,
)
from report_to_wechat.adapters.ooxml.docx_package import (
    DocxPackage,
    open_docx_package,
    read_bounded_headers,
)
from report_to_wechat.adapters.ooxml.docx_titles import final_view_text
from report_to_wechat.adapters.ooxml.docx_toc import has_table_headings_from_roots
from report_to_wechat.adapters.ooxml.zip_guard import (
    ZipGuardError,
    open_bounded_zip,
    read_bounded_info,
)
from report_to_wechat.domain.wechat_style import (
    OutlineHeading,
    loose_text_key,
    normalize_text,
)

TITLE_TAGS: tuple[str, ...] = ("Indicator_SecondTitle", "Indicator_ReportTitle")
ETA_SUMMARY_CONTROLS: tuple[str, ...] = ("报告摘要", "AUTO_SAVE_Summary")
_CHART_PART_RE = re.compile(r"word/charts/chart\d+\.xml")
_PAGES_TAG_RE = re.compile(rb"<Pages>(\d{1,6})</Pages>")
_CIRCLED_NUM_PREFIX_RE = re.compile(r"^[①-⒛㉑-㉟㊱-㊿❶-➓㈠-㈩㊀-㊉]+[\s.、．]*")
_SMALL_PART_LIMIT = 1024 * 1024
_PARSE_ERRORS = (ZipGuardError, OSError, zipfile.BadZipFile, ET.ParseError, KeyError)
_STRICT_CHART_NS = "http://purl.oclc.org/ooxml/drawingml/chart"
_STRICT_REL_NS = "http://purl.oclc.org/ooxml/officeDocument/relationships"
_EXT_DATA_TAGS = frozenset(
    (f"{{{CHART_NS}}}externalData", f"{{{_STRICT_CHART_NS}}}externalData")
)
_REL_ID_ATTRS = (f"{{{REL_NS}}}id", f"{{{_STRICT_REL_NS}}}id")
_HYPERLINK_TYPES = frozenset((HYPERLINK_TYPE, f"{_STRICT_REL_NS}/hyperlink"))


def _wanted_style_map(matching_cfg: Mapping[str, object]) -> dict[str, int]:
    result: dict[str, int] = {}
    for level in (1, 2, 3):
        raw = matching_cfg.get(f"heading_level_{level}_style_names")
        if not isinstance(raw, Sequence) or isinstance(raw, (str, bytes)):
            continue
        for name in raw:
            norm = normalize_text(str(name))
            if norm:
                result[norm.lower()] = level
    return result


def _paragraph_style_names(styles_root: ET.Element, ns: str) -> dict[str, str]:
    style_map: dict[str, str] = {}
    type_attr = w_tag("type", ns)
    id_attr = w_tag("styleId", ns)
    val_attr = w_tag("val", ns)
    name_tag = w_tag("name", ns)
    for style in styles_root.findall(w_tag("style", ns)):
        stype = (style.get(type_attr) or "paragraph").strip().lower()
        if stype != "paragraph":
            continue
        style_id = style.get(id_attr)
        name_el = style.find(name_tag)
        if not style_id or name_el is None:
            continue
        style_name = normalize_text(name_el.get(val_attr) or "")
        if style_name:
            style_map[style_id] = style_name
    return style_map


def _paragraph_style_id(paragraph: ET.Element, ns: str) -> str:
    ppr = paragraph.find(w_tag("pPr", ns))
    if ppr is None:
        return ""
    pstyle = ppr.find(w_tag("pStyle", ns))
    if pstyle is None:
        return ""
    return pstyle.get(w_tag("val", ns)) or ""


def _body_paragraphs(doc_root: ET.Element, doc_ns: str) -> list[ET.Element]:
    body = doc_root.find(w_tag("body", doc_ns))
    if body is None:
        return []
    p_tag = w_tag("p", doc_ns)
    return [child for child in iter_mc_children(body) if child.tag == p_tag]


def _outline_from_roots(
    doc_root: ET.Element,
    doc_ns: str,
    styles_root: ET.Element,
    styles_ns: str,
    target_names: dict[str, int],
) -> list[OutlineHeading]:
    style_id_to_name = _paragraph_style_names(styles_root, styles_ns)
    outline: list[OutlineHeading] = []
    for para in _body_paragraphs(doc_root, doc_ns):
        style_name = normalize_text(
            style_id_to_name.get(_paragraph_style_id(para, doc_ns), "")
        )
        level = target_names.get(style_name.lower())
        if not level:
            continue
        text = normalize_text(final_view_text(para, doc_ns))
        if text:
            outline.append(OutlineHeading(level=level, text=text))
    return outline


def _heading_occurrence_key(text: str) -> str:
    cleaned = _CIRCLED_NUM_PREFIX_RE.sub("", normalize_text(text))
    return loose_text_key(cleaned)


def _occurrences_from_roots(
    doc_root: ET.Element,
    doc_ns: str,
    styles_root: ET.Element,
    styles_ns: str,
    target_names: dict[str, int],
) -> dict[str, list[int]]:
    style_id_to_name = _paragraph_style_names(styles_root, styles_ns)
    occurrences: dict[str, list[int]] = {}
    for para in _body_paragraphs(doc_root, doc_ns):
        style_name = normalize_text(
            style_id_to_name.get(_paragraph_style_id(para, doc_ns), "")
        )
        level = target_names.get(style_name.lower(), 0)
        key = _heading_occurrence_key(final_view_text(para, doc_ns))
        if key:
            occurrences.setdefault(key, []).append(level)
    return {
        key: levels
        for key, levels in occurrences.items()
        if any(lvl > 0 for lvl in levels) and any(lvl == 0 for lvl in levels)
    }


def _collect_title_controls(node: ET.Element, doc_ns: str, out: list[str]) -> None:
    sdt_tag, sdt_pr_tag = w_tag("sdt", doc_ns), w_tag("sdtPr", doc_ns)
    tag_tag, val_attr = w_tag("tag", doc_ns), w_tag("val", doc_ns)
    skipped = frozenset((w_tag("del", doc_ns), w_tag("moveFrom", doc_ns)))

    def walk(current: ET.Element) -> None:
        for child in iter_mc_children(current):
            if child.tag in skipped or is_deleted_table_row(child, doc_ns):
                continue
            if child.tag == sdt_tag:
                props = child.find(sdt_pr_tag)
                if is_showing_placeholder(props, doc_ns):
                    continue
                tag = props.find(tag_tag) if props is not None else None
                if tag is not None and tag.get(val_attr) in TITLE_TAGS:
                    out.append(final_view_text(child, doc_ns))
            walk(child)

    walk(node)


def classify_docx_kind(
    headers: Sequence[str],
    titles: Sequence[str],
    *,
    has_body_headings: bool,
) -> tuple[str, str]:
    """Classify `(framework, title_kind)` from header texts, cover titles, and body headings.

    Explicit cover header keywords (`周报`, `点评`, `深度`) take precedence over title text.
    """
    header_text = re.sub(r"\s+", "", "".join(headers))
    if "周报" in header_text:
        return "weekly", "weekly"
    framework = "depth" if has_body_headings else "comment"
    if "点评" in header_text:
        return framework, "comment"
    if "深度" in header_text:
        return framework, "depth"
    title_texts = [re.sub(r"\s+", "", title) for title in titles]
    if any(title.endswith("周报") for title in title_texts):
        return "weekly", "weekly"
    title_combined = "".join(title_texts)
    if "点评" in title_combined:
        return framework, "comment"
    if "深度" in title_combined:
        return framework, "depth"
    return framework, framework


def _headers_from_package(package: DocxPackage) -> list[str]:
    return list(package.header_texts(final_view_text))


def docx_parts(
    source: Path, *, package: DocxPackage | None = None
) -> tuple[list[str], list[str]] | None:
    """Return `(headers, titles)` extracted from a `.docx` package, or None if unreadable."""
    pkg = package if package is not None else open_docx_package(source)
    if pkg is None:
        return None
    doc_part = pkg.document_part()
    if doc_part is None:
        return None
    headers = _headers_from_package(pkg)
    titles: list[str] = []
    _collect_title_controls(doc_part[0], doc_part[1], titles)
    return headers, titles


def _read_header_texts(
    source: Path, *, package: DocxPackage | None = None
) -> list[str]:
    if package is not None:
        return _headers_from_package(package)
    return list(read_bounded_headers(source, final_view_text))


def header_company(source: Path, *, package: DocxPackage | None = None) -> str:
    """Extract fallback company name before `证券研究报告` from `.docx` headers."""
    for text in _read_header_texts(source, package=package):
        cleaned = re.sub(r"\s+", " ", text).strip()
        lead = cleaned.split("证券研究报告")[0].strip()
        if lead and lead != cleaned:
            return lead
    return ""


def _has_matching_headings_from_roots(
    doc_root: ET.Element,
    doc_ns: str,
    styles_part: tuple[ET.Element, str] | None,
    target_names: dict[str, int],
) -> bool:
    if not target_names or styles_part is None:
        return False
    styles_root, styles_ns = styles_part
    return bool(
        _outline_from_roots(doc_root, doc_ns, styles_root, styles_ns, target_names)
    ) or has_table_headings_from_roots(
        doc_root, doc_ns, styles_root, styles_ns, set(target_names)
    )


def detect_kind_from_docx(
    source: Path,
    matching_cfg: Mapping[str, object],
    *,
    package: DocxPackage | None = None,
) -> tuple[str, str] | None:
    """Detect `(framework, title_kind)` in a single bounded ZIP read, or return None."""
    pkg = package if package is not None else open_docx_package(source)
    if pkg is None:
        return None
    target_names = _wanted_style_map(matching_cfg)
    doc_part = pkg.document_part()
    if doc_part is None:
        return None
    if target_names and pkg.styles_parse_error:
        return None
    headers = _headers_from_package(pkg)
    doc_root, doc_ns = doc_part
    titles: list[str] = []
    _collect_title_controls(doc_root, doc_ns, titles)
    has_headings = _has_matching_headings_from_roots(
        doc_root, doc_ns, pkg.styles_part(), target_names
    )
    return classify_docx_kind(headers, titles, has_body_headings=has_headings)


def _doc_and_styles_from_source(
    docx_path: Path, *, package: DocxPackage | None = None
) -> tuple[ET.Element, str, ET.Element, str] | None:
    pkg = package if package is not None else open_docx_package(docx_path)
    if pkg is None:
        return None
    doc_part = pkg.document_part()
    styles_part = pkg.styles_part()
    if doc_part is None or styles_part is None:
        return None
    return doc_part[0], doc_part[1], styles_part[0], styles_part[1]


def extract_docx_heading_outline(
    docx_path: Path,
    matching_cfg: Mapping[str, object],
    *,
    package: DocxPackage | None = None,
) -> list[OutlineHeading]:
    """Extract ordered top-level heading entries matching configured body heading styles."""
    target_names = _wanted_style_map(matching_cfg)
    if not target_names:
        return []
    loaded = _doc_and_styles_from_source(docx_path, package=package)
    if loaded is None:
        return []
    doc_root, doc_ns, styles_root, styles_ns = loaded
    return _outline_from_roots(doc_root, doc_ns, styles_root, styles_ns, target_names)


def extract_docx_heading_text_occurrences(
    docx_path: Path,
    matching_cfg: Mapping[str, object],
    *,
    package: DocxPackage | None = None,
) -> dict[str, list[int]]:
    """Return occurrence sequences for texts appearing as both body and heading paragraphs."""
    target_names = _wanted_style_map(matching_cfg)
    if not target_names:
        return {}
    loaded = _doc_and_styles_from_source(docx_path, package=package)
    if loaded is None:
        return {}
    doc_root, doc_ns, styles_root, styles_ns = loaded
    return _occurrences_from_roots(
        doc_root, doc_ns, styles_root, styles_ns, target_names
    )


def _sdt_label(props: ET.Element, ns: str) -> str:
    label_tags = (w_tag("alias", ns), w_tag("tag", ns))
    val_attr = w_tag("val", ns)
    parts = [c.get(val_attr) or "" for c in props if c.tag in label_tags]
    return re.sub(r"\s+", " ", " ".join(parts))


def _sdt_summary_chars(sdt: ET.Element, ns: str) -> int | None:
    props = sdt.find(w_tag("sdtPr", ns))
    content = sdt.find(w_tag("sdtContent", ns))
    if props is None or content is None or is_showing_placeholder(props, ns):
        return None
    label = _sdt_label(props, ns)
    if not any(key in label for key in ETA_SUMMARY_CONTROLS):
        return None
    t_tag = w_tag("t", ns)
    return sum(len(t.text or "") for t in content.iter(t_tag))


def _first_page_char_count(root: ET.Element, ns: str) -> int:
    chars = 0
    body = root.find(w_tag("body", ns))
    if body is None:
        return 0
    page_break = w_tag("lastRenderedPageBreak", ns)
    br_tag, type_attr, t_tag = w_tag("br", ns), w_tag("type", ns), w_tag("t", ns)
    for element in body.iter():
        if element.tag == page_break or (
            element.tag == br_tag and element.get(type_attr) == "page"
        ):
            break
        if element.tag == t_tag:
            chars += len(element.text or "")
    return chars


def _summary_extent(root: ET.Element, ns: str) -> tuple[int, int]:
    for sdt in root.iter(w_tag("sdt", ns)):
        found = _sdt_summary_chars(sdt, ns)
        if found is not None:
            return found, 1
    return _first_page_char_count(root, ns), 0


def _read_small(
    archive: zipfile.ZipFile,
    first_by_name: dict[str, zipfile.ZipInfo],
    name: str,
) -> bytes:
    info = first_by_name.get(name)
    if info is None or info.file_size > _SMALL_PART_LIMIT:
        return b""
    return archive.read(info)


def _external_data_rel_id(chart_xml: bytes) -> str | None:
    if not chart_xml:
        return None
    try:
        root = ET.fromstring(chart_xml)
    except ET.ParseError:
        return None
    for child in root:
        if child.tag not in _EXT_DATA_TAGS:
            continue
        for attr in _REL_ID_ATTRS:
            rid = child.get(attr)
            if rid:
                return rid
    return None


def _is_external_workbook_rel(rels_xml: bytes, rid: str) -> bool:
    if not rels_xml:
        return False
    try:
        rels_root = ET.fromstring(rels_xml)
    except ET.ParseError:
        return False
    for rel in rels_root:
        if rel.get("Id") != rid:
            continue
        return (
            rel.get("TargetMode") == "External"
            and rel.get("Type") not in _HYPERLINK_TYPES
        )
    return False


def _count_linked_charts(
    archive: zipfile.ZipFile,
    first: dict[str, zipfile.ZipInfo],
    charts: list[str],
) -> int:
    linked = 0
    for name in charts:
        rid = _external_data_rel_id(_read_small(archive, first, name))
        if rid is None:
            continue
        rels = name.replace("charts/", "charts/_rels/", 1) + ".rels"
        if _is_external_workbook_rel(_read_small(archive, first, rels), rid):
            linked += 1
    return linked


def _archive_feature_counts(
    archive: zipfile.ZipFile,
    infos: list[zipfile.ZipInfo],
    first: dict[str, zipfile.ZipInfo],
) -> tuple[int, int, int, int, int, int | None]:
    media = [i for i in infos if i.filename.startswith("word/media/")]
    media_bytes = sum(i.file_size for i in media)
    charts = [name for name in first if _CHART_PART_RE.fullmatch(name)]
    linked = _count_linked_charts(archive, first, charts)
    embeddings = sum(1 for name in first if name.startswith("word/embeddings/"))
    pages_match = _PAGES_TAG_RE.search(_read_small(archive, first, "docProps/app.xml"))
    pages = int(pages_match.group(1)) if pages_match is not None else None
    return len(media), media_bytes, len(charts), len(charts) - linked, embeddings, pages


def _xml_body_counts(xml: ET.Element, doc_ns: str) -> tuple[int, int, int]:
    paragraphs = sum(1 for _ in xml.iter(w_tag("p", doc_ns)))
    tables = sum(1 for _ in xml.iter(w_tag("tbl", doc_ns)))
    chars = sum(len(t.text or "") for t in xml.iter(w_tag("t", doc_ns)))
    return paragraphs, tables, chars


def docx_stats(source: Path) -> dict[str, int | None] | None:
    """Extract lightweight ETA workload features from `.docx` in a single bounded ZIP read."""
    if source.suffix.lower() != ".docx":
        return None
    try:
        with open_bounded_zip(source) as archive:
            infos = archive.infolist()
            first = {info.filename: info for info in reversed(infos)}
            doc_info = first.get("word/document.xml")
            if doc_info is None:
                return None
            xml = ET.fromstring(read_bounded_info(archive, doc_info))
            doc_ns = resolve_word_ns(xml, "document")
            if doc_ns is None:
                return None
            counts = _archive_feature_counts(archive, infos, first)
        summary_chars, summary_control = _summary_extent(xml, doc_ns)
        paragraphs, tables, chars = _xml_body_counts(xml, doc_ns)
        media_count, media_bytes, charts, charts_local, embeddings, pages = counts
        return {
            "size": source.stat().st_size,
            "media_count": media_count,
            "media_bytes": media_bytes,
            "summary_chars": summary_chars,
            "summary_control": summary_control,
            "paragraphs": paragraphs,
            "tables": tables,
            "chars": chars,
            "charts": charts,
            "charts_local": charts_local,
            "embeddings": embeddings,
            "pages": pages,
        }
    except _PARSE_ERRORS:
        return None
