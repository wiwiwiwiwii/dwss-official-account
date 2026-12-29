"""Relink embedded local .docx charts to an external missing workbook with autoUpdate=0.

Applies Opus 5.6 A-6: writes temporary relinked `.docx` with `ZIP_STORED` and verifies
structural tree equivalence in memory via `chart_guards.verify_relinked`.
"""

from __future__ import annotations

import posixpath
import re
import zipfile
import zlib
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.chart_guards import (
    AFTER_CHART,
    CHART_CONTENT_TYPE,
    CHART_NS,
    CHARTEX_SUFFIX,
    CT_NS,
    EXT_DATA_TAG,
    HYPERLINK_TYPE,
    INSERT_BEFORE,
    OLE_LINK_TYPE,
    PKG_REL_NS,
    REL_ID_ATTR,
    REL_NS,
    W_NS,
    SkipChart,
    VerifyInput,
    chart_guard,
    document_guard,
    local_name,
    root_start_match,
    verify_relinked,
)
from report_to_wechat.adapters.ooxml.zip_guard import (
    MAX_ZIP_ENTRIES,
    ZipGuardError,
    is_same_file_target,
    open_bounded_zip,
    read_bounded_member,
    write_bounded_stored_zip,
)

__all__ = [
    "CHART_CONTENT_TYPE",
    "CHART_NS",
    "CT_NS",
    "HYPERLINK_TYPE",
    "OLE_LINK_TYPE",
    "PKG_REL_NS",
    "REL_NS",
    "W_NS",
    "ChartRelinkEntry",
    "RelinkResult",
    "relink_local_charts",
]

_START_TAG = r"<{name}(?:\s+[^\s=/>]+\s*=\s*(?:\"[^\"]*\"|'[^']*'))*\s*/?>"
_XMLNS_ATTR = re.compile(r"\sxmlns(?::([\w.\-]+))?\s*=\s*(?:\"([^\"]*)\"|'([^']*)')")
_ATTR = r"\s{name}\s*=\s*(?:\"([^\"]*)\"|'([^']*)')"


@dataclass(frozen=True, slots=True)
class ChartRelinkEntry:
    """Outcome for a single chart part inspected during relinking."""

    part: str
    action: str
    reason: str | None = None


@dataclass(frozen=True, slots=True)
class RelinkResult:
    """Summary returned by `relink_local_charts`."""

    changed: bool
    document_skip: str | None
    charts: tuple[ChartRelinkEntry, ...]
    counts: dict[str, int]


@dataclass(frozen=True, slots=True)
class _ChartContext:
    root: ET.Element
    chart_text: str
    chart_bom: bytes
    root_tag: re.Match[str]
    chart_prefix: str
    tail: list[tuple[str, str]]
    rels_text: str | None
    rels_bom: bytes
    relations: dict[str, ET.Element]


def _ns(tag: str) -> str:
    return tag[1:].split("}", 1)[0] if tag.startswith("{") else ""


def _decode_utf8(data: bytes) -> tuple[str, bytes]:
    bom = b""
    if data.startswith(b"\xef\xbb\xbf"):
        bom, data = data[:3], data[3:]
    head = data[:200].decode("ascii", "replace")
    declared = re.match(r"<\?xml[^>]*encoding\s*=\s*[\"']([^\"']+)[\"']", head)
    if declared:
        enc = declared.group(1).lower().replace("_", "-")
        if enc not in {"utf-8", "utf8"}:
            raise SkipChart("encoding")
    try:
        return data.decode("utf-8"), bom
    except UnicodeDecodeError as exc:
        raise SkipChart("encoding") from exc


def _attr(tag_text: str, name: str) -> str | None:
    found = re.search(_ATTR.format(name=re.escape(name)), tag_text)
    if found is None:
        return None
    return found.group(1) if found.group(1) is not None else found.group(2)


def _prefix_for(start_tag: str, uri: str) -> str | None:
    for match in _XMLNS_ATTR.finditer(start_tag):
        value = match.group(2) if match.group(2) is not None else match.group(3)
        if value == uri:
            return match.group(1) or ""
    return None


def _declared_prefixes(start_tag: str) -> set[str]:
    return {match.group(1) or "" for match in _XMLNS_ATTR.finditer(start_tag)}


def _qname(prefix: str, local: str) -> str:
    return f"{prefix}:{local}" if prefix else local


def _rels_name(part: str) -> str:
    folder, base = posixpath.split(part)
    return posixpath.join(folder, "_rels", base + ".rels")


def _xml_attr(value: str) -> str:
    return value.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;")


def _new_rel(prefix: str, rid: str, target: str) -> str:
    tag = _qname(prefix, "Relationship")
    return (
        f'<{tag} Id="{rid}" Type="{OLE_LINK_TYPE}" '
        f'Target="{_xml_attr(target)}" TargetMode="External"/>'
    )


def _rels_entries(rels_text: str) -> tuple[str, list[re.Match[str]]]:
    root = root_start_match(rels_text)
    prefix = _prefix_for(root.group(0), PKG_REL_NS)
    if prefix is None:
        raise SkipChart("rels_namespace")
    tag = re.escape(_qname(prefix, "Relationship")) + r"(?=[\s/>])"
    pattern = re.compile(_START_TAG.format(name=tag))
    return prefix, list(pattern.finditer(rels_text))


def _unique_id(taken: set[str]) -> str:
    index = 1
    while f"rIdRelink{index}" in taken:
        index += 1
    return f"rIdRelink{index}"


def _validate_tail_order(children: list[ET.Element]) -> list[tuple[str, str]]:
    names = [(_ns(child.tag), local_name(child.tag)) for child in children]
    try:
        chart_index = names.index((CHART_NS, "chart"))
    except ValueError as exc:
        raise SkipChart("no_chart_element") from exc
    tail = names[chart_index + 1 :]
    if any(ns != CHART_NS or name not in AFTER_CHART for ns, name in tail):
        raise SkipChart("unexpected_layout")
    order = [AFTER_CHART.index(name) for _, name in tail]
    if order != sorted(order) or len(set(order)) != len(order):
        raise SkipChart("unexpected_layout")
    return tail


def _build_chart_context(
    chart_bytes: bytes,
    rels_bytes: bytes | None,
) -> _ChartContext:
    chart_text, chart_bom = _decode_utf8(chart_bytes)
    try:
        root = ET.fromstring(chart_bytes)
    except ET.ParseError as exc:
        raise SkipChart("chart_unparsable") from exc
    if root.tag != f"{{{CHART_NS}}}chartSpace":
        raise SkipChart("not_chartspace")
    rels_text, rels_bom = (
        _decode_utf8(rels_bytes) if rels_bytes is not None else (None, b"")
    )
    relations: dict[str, ET.Element] = {}
    if rels_bytes is not None:
        try:
            rels_root = ET.fromstring(rels_bytes)
        except ET.ParseError as exc:
            raise SkipChart("rels_unparsable") from exc
        relations = {rel.get("Id") or "": rel for rel in rels_root if rel.get("Id")}
    root_tag = root_start_match(chart_text)
    chart_prefix = _prefix_for(root_tag.group(0), CHART_NS)
    if chart_prefix is None:
        raise SkipChart("chart_namespace_not_on_root")
    tail = _validate_tail_order(list(root))
    return _ChartContext(
        root=root,
        chart_text=chart_text,
        chart_bom=chart_bom,
        root_tag=root_tag,
        chart_prefix=chart_prefix,
        tail=tail,
        rels_text=rels_text,
        rels_bom=rels_bom,
        relations=relations,
    )


def _rewrite_auto_update(inner: str, auto_qname: str) -> str:
    pattern = re.compile(_START_TAG.format(name=re.escape(auto_qname) + r"(?=[\s/>])"))
    auto_tags = list(pattern.finditer(inner))
    if len(auto_tags) > 1:
        raise SkipChart("ambiguous_text")
    if not auto_tags:
        return f'<{auto_qname} val="0"/>' + inner
    tag = auto_tags[0].group(0)
    if _attr(tag, "val") is not None:
        fixed = re.sub(_ATTR.format(name="val"), ' val="0"', tag, count=1)
    elif tag.endswith("/>"):
        fixed = tag[:-2].rstrip() + ' val="0"/>'
    else:
        fixed = tag[:-1] + ' val="0">'
    return inner[: auto_tags[0].start()] + fixed + inner[auto_tags[0].end() :]


def _replace_external_element(
    chart_text: str,
    start: re.Match[str],
    chart_prefix: str,
) -> str:
    ext_qname = _qname(chart_prefix, "externalData")
    auto_qname = _qname(chart_prefix, "autoUpdate")
    if start.group(0).endswith("/>"):
        new_el = (
            start.group(0)[:-2].rstrip() + f'><{auto_qname} val="0"/></{ext_qname}>'
        )
        return chart_text[: start.start()] + new_el + chart_text[start.end() :]
    close = re.compile(rf"</{re.escape(ext_qname)}\s*>").search(chart_text, start.end())
    if close is None:
        raise SkipChart("ambiguous_text")
    inner = _rewrite_auto_update(chart_text[start.end() : close.start()], auto_qname)
    new_el = start.group(0) + inner + chart_text[close.start() : close.end()]
    return chart_text[: start.start()] + new_el + chart_text[close.end() :]


def _retarget_external_data(
    ctx: _ChartContext,
    external: ET.Element,
    target_uri: str,
) -> tuple[str, str, str]:
    rid = external.get(REL_ID_ATTR)
    if not rid:
        raise SkipChart("externaldata_no_id")
    if rid not in ctx.relations or ctx.rels_text is None:
        raise SkipChart("externaldata_rel_missing")
    ext_qname = _qname(ctx.chart_prefix, "externalData")
    starts = list(
        re.finditer(
            _START_TAG.format(name=re.escape(ext_qname) + r"(?=[\s/>])"),
            ctx.chart_text,
        )
    )
    if len(starts) != 1:
        raise SkipChart("ambiguous_text")
    new_chart = _replace_external_element(ctx.chart_text, starts[0], ctx.chart_prefix)
    prefix, entries = _rels_entries(ctx.rels_text)
    hits = [match for match in entries if _attr(match.group(0), "Id") == rid]
    if len(hits) != 1 or not hits[0].group(0).endswith("/>"):
        raise SkipChart("rels_unusual")
    replacement = _new_rel(prefix, rid, target_uri)
    new_rels = (
        ctx.rels_text[: hits[0].start()] + replacement + ctx.rels_text[hits[0].end() :]
    )
    return rid, new_chart, new_rels


def _find_insert_position(ctx: _ChartContext) -> int:
    chart_close = rf"</{re.escape(_qname(ctx.chart_prefix, 'chart'))}\s*>"
    closes = list(re.finditer(chart_close, ctx.chart_text))
    if len(closes) != 1:
        raise SkipChart("ambiguous_text")
    for _, name in ctx.tail:
        if name in INSERT_BEFORE:
            tag = re.escape(_qname(ctx.chart_prefix, name)) + r"(?=[\s/>])"
            found = re.compile(_START_TAG.format(name=tag)).search(
                ctx.chart_text,
                closes[0].end(),
            )
            if found is None:
                raise SkipChart("ambiguous_text")
            return found.start()
    space_close = rf"</{re.escape(_qname(ctx.chart_prefix, 'chartSpace'))}\s*>"
    ends = list(re.finditer(space_close, ctx.chart_text))
    if len(ends) != 1:
        raise SkipChart("ambiguous_text")
    return ends[0].start()


def _append_relationship(rels_text: str | None, rid: str, target_uri: str) -> str:
    if rels_text is None:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            f'<Relationships xmlns="{PKG_REL_NS}">'
            f"{_new_rel('', rid, target_uri)}</Relationships>"
        )
    prefix, _ = _rels_entries(rels_text)
    root_tag = root_start_match(rels_text)
    rels_qname = _qname(prefix, "Relationships")
    closing = list(re.finditer(rf"</{re.escape(rels_qname)}\s*>", rels_text))
    entry = _new_rel(prefix, rid, target_uri)
    if root_tag.group(0).endswith("/>") and not closing:
        return (
            rels_text[: root_tag.start()]
            + root_tag.group(0)[:-2].rstrip()
            + ">"
            + entry
            + f"</{rels_qname}>"
            + rels_text[root_tag.end() :]
        )
    if len(closing) == 1:
        at = closing[0].start()
        return rels_text[:at] + entry + rels_text[at:]
    raise SkipChart("rels_unusual")


def _unused_rel_prefix(taken: set[str]) -> str:
    for candidate in ("r", "rl", "rrel", "relns"):
        if candidate not in taken:
            return candidate
    index = 1
    while f"rrel{index}" in taken:
        index += 1
    return f"rrel{index}"


def _insert_external_data(
    ctx: _ChartContext,
    target_uri: str,
) -> tuple[str, str, str]:
    rid = _unique_id(set(ctx.relations))
    rel_prefix = _prefix_for(ctx.root_tag.group(0), REL_NS)
    declaration = ""
    if not rel_prefix:
        rel_prefix = _unused_rel_prefix(_declared_prefixes(ctx.root_tag.group(0)))
        declaration = f' xmlns:{rel_prefix}="{REL_NS}"'
    ext_qname = _qname(ctx.chart_prefix, "externalData")
    auto_qname = _qname(ctx.chart_prefix, "autoUpdate")
    element = (
        f'<{ext_qname}{declaration} {rel_prefix}:id="{rid}">'
        f'<{auto_qname} val="0"/></{ext_qname}>'
    )
    position = _find_insert_position(ctx)
    new_chart = ctx.chart_text[:position] + element + ctx.chart_text[position:]
    new_rels = _append_relationship(ctx.rels_text, rid, target_uri)
    return rid, new_chart, new_rels


def _relink_single_chart(
    chart_bytes: bytes,
    rels_bytes: bytes | None,
    target_uri: str,
) -> tuple[str, bytes, bytes]:
    ctx = _build_chart_context(chart_bytes, rels_bytes)
    external = next((c for c in ctx.root if c.tag == EXT_DATA_TAG), None)
    if external is not None:
        linked = ctx.relations.get(external.get(REL_ID_ATTR) or "")
        if linked is not None and linked.get("TargetMode") == "External":
            return "linked", chart_bytes, rels_bytes or b""
    reason = chart_guard(ctx.root)
    if reason is not None:
        raise SkipChart(reason)
    if external is not None:
        rid, new_chart, new_rels = _retarget_external_data(ctx, external, target_uri)
        action = "retargeted"
    else:
        rid, new_chart, new_rels = _insert_external_data(ctx, target_uri)
        action = "inserted"
    chart_out = ctx.chart_bom + new_chart.encode("utf-8")
    rels_out = ctx.rels_bom + new_rels.encode("utf-8")
    verify_relinked(
        VerifyInput(
            old_root=ctx.root,
            old_text=ctx.chart_text,
            chart_out=chart_out,
            old_relations=ctx.relations,
            rels_out=rels_out,
            rid=rid,
            target_uri=target_uri,
        )
    )
    return action, chart_out, rels_out


def _content_types(archive: zipfile.ZipFile) -> tuple[dict[str, str], set[str]]:
    data = read_bounded_member(archive, "[Content_Types].xml")
    if data is None:
        raise SkipChart("no_content_types")
    try:
        root = ET.fromstring(data)
    except ET.ParseError as exc:
        raise SkipChart("content_types_unparsable") from exc
    overrides: dict[str, str] = {}
    defaults: set[str] = set()
    for item in root:
        name = local_name(item.tag)
        if name == "Override":
            part = (item.get("PartName") or "").lstrip("/")
            overrides[part] = item.get("ContentType") or ""
        elif name == "Default":
            defaults.add((item.get("Extension") or "").lower())
    return overrides, defaults


def _process_chart_parts(
    archive: zipfile.ZipFile,
    charts: list[str],
    defaults: set[str],
    target_uri: str,
) -> tuple[list[ChartRelinkEntry], dict[str, bytes]]:
    entries: list[ChartRelinkEntry] = []
    replacements: dict[str, bytes] = {}
    for part in charts:
        try:
            chart_bytes = read_bounded_member(archive, part)
            if chart_bytes is None:
                raise SkipChart("part_missing")
            rels_name = _rels_name(part)
            rels_bytes = read_bounded_member(archive, rels_name)
            if rels_bytes is None and "rels" not in defaults:
                raise SkipChart("no_rels_content_type")
            action, chart_out, rels_out = _relink_single_chart(
                chart_bytes,
                rels_bytes,
                target_uri,
            )
            entries.append(ChartRelinkEntry(part=part, action=action))
            if action != "linked":
                replacements[part] = chart_out
                replacements[rels_name] = rels_out
        except SkipChart as skip:
            entries.append(
                ChartRelinkEntry(part=part, action="skipped", reason=str(skip))
            )
    return entries, replacements


def _build_counts(
    entries: list[ChartRelinkEntry],
    document_skip: str | None,
) -> dict[str, int]:
    counts: Counter[str] = Counter(
        entry.action if entry.action != "skipped" else f"skipped:{entry.reason}"
        for entry in entries
    )
    if document_skip is not None:
        counts[f"document:{document_skip}"] += 1
    return dict(counts)


def _relink_opened_archive(
    archive: zipfile.ZipFile,
    dst: Path,
    target_uri: str,
) -> tuple[bool, list[ChartRelinkEntry]]:
    infos = archive.infolist()
    overrides, defaults = _content_types(archive)
    entries = [
        ChartRelinkEntry(part=part, action="skipped", reason="chartex")
        for part, kind in sorted(overrides.items())
        if kind.lower().endswith(CHARTEX_SUFFIX)
    ]
    charts = sorted(
        part for part, kind in overrides.items() if kind == CHART_CONTENT_TYPE
    )
    if not charts:
        raise SkipChart("no_charts")
    chart_entries, replacements = _process_chart_parts(
        archive,
        charts,
        defaults,
        target_uri,
    )
    entries.extend(chart_entries)
    if replacements:
        doc_reason = document_guard(archive, overrides)
        if doc_reason is not None:
            raise SkipChart(doc_reason)
        write_bounded_stored_zip(archive, infos, replacements, dst)
        return True, entries
    return False, entries


def relink_local_charts(
    src: Path,
    dst: Path,
    missing_target: Path,
) -> RelinkResult:
    """Relink safe local charts in `src` to `missing_target` URI and write `dst`.

    Writes `dst` (using `ZIP_STORED`) only when at least one chart is rewritten;
    otherwise leaves `dst` uncreated and returns `RelinkResult(changed=False, ...)`.
    """
    if is_same_file_target(src, dst):
        skip_reason = "same_source_and_dest"
        return RelinkResult(
            changed=False,
            document_skip=skip_reason,
            charts=(),
            counts=_build_counts([], skip_reason),
        )
    target_uri = Path(missing_target).resolve().as_uri()
    entries: list[ChartRelinkEntry] = []
    document_skip: str | None = None
    changed = False
    try:
        with open_bounded_zip(
            src,
            max_entries=MAX_ZIP_ENTRIES,
            reject_duplicates=True,
        ) as archive:
            changed, entries = _relink_opened_archive(archive, dst, target_uri)
    except (SkipChart, ZipGuardError) as skip:
        document_skip = str(skip)
    except (zipfile.BadZipFile, zlib.error, OSError):
        document_skip = "bad_zip"
    return RelinkResult(
        changed=changed,
        document_skip=document_skip,
        charts=tuple(entries),
        counts=_build_counts(entries, document_skip),
    )
