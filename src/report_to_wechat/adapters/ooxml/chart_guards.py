"""Safety guards and in-memory structural verification for local .docx chart relinking.

Verifies chart caches, document field/external-relationship guards, and Opus 5.6 A-6
in-memory structural tree equality (without redundant XML roundtrip serialization).
"""

from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.zip_guard import read_bounded_member

CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
OLE_LINK_TYPE = REL_NS + "/oleObject"
HYPERLINK_TYPE = REL_NS + "/hyperlink"

CHART_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
CHARTEX_SUFFIX = "chartex+xml"
FIELD_PART_SUFFIXES = (
    "wordprocessingml.document.main+xml",
    "wordprocessingml.template.main+xml",
    "ms-word.document.macroEnabled.main+xml",
    "ms-word.template.macroEnabledTemplate.main+xml",
    "wordprocessingml.header+xml",
    "wordprocessingml.footer+xml",
    "wordprocessingml.footnotes+xml",
    "wordprocessingml.endnotes+xml",
)
PATH_FIELDS = re.compile(
    r"\b(FILENAME|INCLUDEPICTURE|INCLUDETEXT|LINK|DDE|DDEAUTO)\b",
    re.IGNORECASE,
)
AFTER_CHART = ("spPr", "txPr", "externalData", "printSettings", "userShapes", "extLst")
INSERT_BEFORE = ("printSettings", "userShapes", "extLst")

ROOT_START = re.compile(
    r"<(?![?!])[^\s/>]+(?:\s+[^\s=/>]+\s*=\s*(?:\"[^\"]*\"|'[^']*'))*\s*/?>"
)
EXT_DATA_TAG = f"{{{CHART_NS}}}externalData"
REL_ID_ATTR = f"{{{REL_NS}}}id"


class SkipChart(Exception):
    """Guard hit or unsafe layout; keep this chart (or document) on the original path."""


@dataclass(frozen=True, slots=True)
class VerifyInput:
    """Inputs required to verify a rewritten chart XML and its `.rels` part."""

    old_root: ET.Element
    old_text: str
    chart_out: bytes
    old_relations: dict[str, ET.Element]
    rels_out: bytes
    rid: str
    target_uri: str


def local_name(tag: str) -> str:
    """Return the local XML tag name without Clark namespace prefix."""
    return tag.rsplit("}", 1)[-1]


def root_start_match(text: str) -> re.Match[str]:
    """Find the first XML root element start tag or raise `SkipChart`."""
    found = ROOT_START.search(text)
    if found is None:
        raise SkipChart("no_root")
    return found


def _parse_int_attr(value: str | None) -> int | None:
    if value is None:
        return None
    try:
        return int(value)
    except ValueError:
        return None


def _validate_cache_point(pt: ET.Element, total: int | None) -> str | None:
    idx = _parse_int_attr(pt.get("idx"))
    if idx is None:
        return "bad_pt"
    if total is None or idx >= total or idx < 0:
        return "pt_out_of_range"
    return None


def _check_cache_points(cache: ET.Element) -> str | None:
    count = next((c for c in cache if local_name(c.tag) == "ptCount"), None)
    total: int | None = None
    if count is not None:
        total = _parse_int_attr(count.get("val"))
        if total is None:
            return "bad_ptcount"
    for pt in cache.iter():
        if local_name(pt.tag) != "pt":
            continue
        err = _validate_cache_point(pt, total)
        if err is not None:
            return err
    return None


def _has_uncached_formula(parent: ET.Element) -> bool:
    children = list(parent)
    has_formula = any(local_name(c.tag) == "f" for c in children)
    if not has_formula:
        return False
    return not any(local_name(c.tag).endswith("Cache") for c in children)


def chart_guard(root: ET.Element) -> str | None:
    """Inspect a single chart tree for pivot sources, missing caches, or bad point bounds."""
    if any(local_name(el.tag) == "pivotSource" for el in root.iter()):
        return "pivot"
    if any(_has_uncached_formula(parent) for parent in root.iter()):
        return "missing_cache"
    for element in root.iter():
        if local_name(element.tag).endswith("Cache"):
            reason = _check_cache_points(element)
            if reason is not None:
                return reason
    return None


def _handle_fld_char(
    kind: str | None,
    stack: list[tuple[list[str], bool]],
    out: list[str],
) -> None:
    if kind == "begin":
        stack.append(([], False))
    elif kind in {"separate", "end"} and stack:
        parts, done = stack[-1]
        if not done:
            out.append("".join(parts))
            stack[-1] = (parts, True)
        if kind == "end":
            stack.pop()


def _record_instr(
    text: str,
    stack: list[tuple[list[str], bool]],
    out: list[str],
) -> None:
    if stack and not stack[-1][1]:
        stack[-1][0].append(text)
    else:
        out.append(text)


def _field_instructions(data: bytes) -> list[str]:
    out: list[str] = []
    stack: list[tuple[list[str], bool]] = []
    instr_tags = {f"{{{W_NS}}}instrText", f"{{{W_NS}}}delInstrText"}
    fld_char_tag = f"{{{W_NS}}}fldChar"
    fld_type_attr = f"{{{W_NS}}}fldCharType"
    fld_simple_tag = f"{{{W_NS}}}fldSimple"
    instr_attr = f"{{{W_NS}}}instr"
    for _, elem in ET.iterparse(io.BytesIO(data), events=("end",)):
        if elem.tag == fld_char_tag:
            _handle_fld_char(elem.get(fld_type_attr), stack, out)
        elif elem.tag in instr_tags:
            _record_instr(elem.text or "", stack, out)
        elif elem.tag == fld_simple_tag:
            out.append(elem.get(instr_attr) or "")
        elem.clear()
    out.extend("".join(parts) for parts, done in stack if not done)
    return out


def _is_relative_target(target: str) -> bool:
    if re.match(r"^[A-Za-z][A-Za-z0-9+.\-]*:", target):
        return False
    return not target.startswith(("\\\\", "//"))


def _check_field_parts(
    archive: zipfile.ZipFile,
    content_types: dict[str, str],
) -> str | None:
    for part, kind in content_types.items():
        if not kind.endswith(FIELD_PART_SUFFIXES):
            continue
        data = read_bounded_member(archive, part)
        if data is None:
            continue
        try:
            instructions = _field_instructions(data)
        except ET.ParseError:
            return "field_part_unparsable"
        if any(PATH_FIELDS.search(text) for text in instructions):
            return "path_field"
    return None


def _check_external_rels(archive: zipfile.ZipFile) -> str | None:
    for info in archive.infolist():
        if not info.filename.endswith(".rels"):
            continue
        data = read_bounded_member(archive, info.filename)
        if data is None:
            continue
        try:
            rels = ET.fromstring(data)
        except ET.ParseError:
            return "rels_unparsable"
        for rel in rels:
            if rel.get("TargetMode") != "External":
                continue
            if rel.get("Type") == HYPERLINK_TYPE:
                continue
            if _is_relative_target(rel.get("Target") or ""):
                return "relative_external"
    return None


def document_guard(
    archive: zipfile.ZipFile,
    content_types: dict[str, str],
) -> str | None:
    """Return skip reason when document has path-dependent fields or relative external rels."""
    field_reason = _check_field_parts(archive, content_types)
    if field_reason is not None:
        return field_reason
    return _check_external_rels(archive)


def _node_header_matches(left: ET.Element, right: ET.Element) -> bool:
    left_key = (left.tag, left.attrib, left.text or "", left.tail or "")
    right_key = (right.tag, right.attrib, right.text or "", right.tail or "")
    return left_key == right_key


def _elements_equal(left: ET.Element, right: ET.Element) -> bool:
    if not _node_header_matches(left, right):
        return False
    left_children = list(left)
    right_children = list(right)
    if len(left_children) != len(right_children):
        return False
    return all(
        _elements_equal(lc, rc)
        for lc, rc in zip(left_children, right_children, strict=True)
    )


def _roots_equal_without_external(old_root: ET.Element, new_root: ET.Element) -> bool:
    if not _node_header_matches(old_root, new_root):
        return False
    old_kids = [c for c in old_root if c.tag != EXT_DATA_TAG]
    new_kids = [c for c in new_root if c.tag != EXT_DATA_TAG]
    if len(old_kids) != len(new_kids):
        return False
    return all(
        _elements_equal(oc, nc) for oc, nc in zip(old_kids, new_kids, strict=True)
    )


def _verify_auto_update(external: ET.Element, rid: str) -> None:
    auto_tag = f"{{{CHART_NS}}}autoUpdate"
    autos = [c for c in external if c.tag == auto_tag]
    if external.get(REL_ID_ATTR) != rid or len(autos) != 1:
        raise SkipChart("verify_failed")
    if autos[0].get("val") != "0":
        raise SkipChart("verify_failed")


def _verify_sibling_order(before: list[str], after: list[str]) -> None:
    if "chart" not in before:
        raise SkipChart("verify_failed")
    if any(name not in INSERT_BEFORE for name in after):
        raise SkipChart("verify_failed")
    if any(name in INSERT_BEFORE for name in before):
        raise SkipChart("verify_failed")


def _verify_external_position(children: list[ET.Element], rid: str) -> None:
    externals = [i for i, c in enumerate(children) if c.tag == EXT_DATA_TAG]
    if len(externals) != 1:
        raise SkipChart("verify_failed")
    idx = externals[0]
    _verify_auto_update(children[idx], rid)
    before = [local_name(c.tag) for c in children[:idx]]
    after = [local_name(c.tag) for c in children[idx + 1 :]]
    _verify_sibling_order(before, after)


def _verify_rels_map(
    new_rels: ET.Element,
    old_relations: dict[str, ET.Element],
    rid: str,
    target_uri: str,
) -> None:
    relations = {r.get("Id") or "": dict(r.attrib) for r in new_rels}
    expected = {key: dict(val.attrib) for key, val in old_relations.items()}
    expected[rid] = {
        "Id": rid,
        "Type": OLE_LINK_TYPE,
        "Target": target_uri,
        "TargetMode": "External",
    }
    if relations != expected or len(list(new_rels)) != len(relations):
        raise SkipChart("verify_failed")


def verify_relinked(check: VerifyInput) -> None:
    """Verify rewritten chart XML and `.rels` preserve all non-externalData structure."""
    try:
        new_root = ET.fromstring(check.chart_out)
        new_rels = ET.fromstring(check.rels_out)
    except ET.ParseError as exc:
        raise SkipChart("verify_failed") from exc
    new_text = check.chart_out.decode("utf-8-sig")
    if root_start_match(new_text).group(0) != root_start_match(check.old_text).group(0):
        raise SkipChart("verify_failed")
    if not _roots_equal_without_external(check.old_root, new_root):
        raise SkipChart("verify_failed")
    _verify_external_position(list(new_root), check.rid)
    _verify_rels_map(new_rels, check.old_relations, check.rid, check.target_uri)
