"""Direct OOXML parsing and discovery for 11-column weekly valuation tables.

Preserves v3.0.2 XML invariants:
- Direct `<w:tc>` inspection (immune to irregular cover tables).
- `<w:gridBefore>` + `<w:gridSpan>` row expansion.
- `<w:tab/>` inside `<w:r>` mapped to `\\t` (ignoring `<w:pPr>/<w:tabs>/<w:tab/>`).
"""

from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import dataclass, field
from enum import Enum, auto
from pathlib import Path
from typing import Protocol

from docx.document import Document as DocxDocument
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.table import Table as DocxTable

from report_to_wechat.adapters.ooxml import open_bounded_zip, read_bounded_member
from report_to_wechat.domain.wechat_style import SOURCE_RE

YEAR_RE = re.compile(r"^\s*\d{4}\s*(?:[AEFae]|[Aa]/[Ee])\s*$")
CAPTION_RE = re.compile(r"^\s*表\s*(?:\d+|[一二三四五六七八九十]+)\s*[：:]")
_SIG_TOKEN_RE = re.compile(r"\[Table_\w+\]")
_SIG_CAPTION_RE = re.compile(r"^[表图]\s*(?:\d+|[一二三四五六七八九十]+)\s*[：:]")

_T = qn("w:t")
_BR = qn("w:br")
_CR = qn("w:cr")
_TAB = qn("w:tab")
_R = qn("w:r")
_P = qn("w:p")
_TC = qn("w:tc")
_TR = qn("w:tr")
_TC_PR = qn("w:tcPr")
_GRID_SPAN = qn("w:gridSpan")
_TR_PR = qn("w:trPr")
_GRID_BEFORE = qn("w:gridBefore")
_TBL_GRID = qn("w:tblGrid")
_GRID_COL = qn("w:gridCol")
_VAL = qn("w:val")
_W_BODY = qn("w:body")
_W_TBL = qn("w:tbl")


class _XmlElement(Protocol):
    tag: str
    text: str | None

    def get(self, key: str) -> str | None: ...
    def find(self, path: str) -> _XmlElement | None: ...
    def findall(self, path: str) -> list[_XmlElement]: ...
    def iter(self, tag: str | None = None) -> Sequence[_XmlElement]: ...
    def getparent(self) -> _XmlElement | None: ...


class _RowKind(Enum):
    EMPTY = auto()
    CAPTION = auto()
    NOTE = auto()
    GROUP_HEADER = auto()
    YEAR_HEADER = auto()
    SECTION = auto()
    DATA = auto()


@dataclass(frozen=True, slots=True)
class ValuationData:
    """Structured 11-column valuation table parsed from a weekly `.docx`."""

    title: str
    group_header: tuple[str, ...]
    year_labels: tuple[str, ...]
    sections: tuple[tuple[str | None, tuple[tuple[str, ...], ...]], ...]
    notes: tuple[str, ...]
    ncols: int


@dataclass(frozen=True, slots=True)
class _CollectedRows:
    title: str
    notes: list[str]
    group_header: list[str] | None
    year_header: tuple[list[str], list[bool]] | None
    body_rows: list[tuple[str, str] | tuple[str, list[str], list[bool]]]


def _para_text(para: _XmlElement) -> str:
    buf: list[str] = []
    for node in para.iter():
        if node.tag == _T:
            buf.append(node.text or "")
        elif node.tag in (_BR, _CR):
            buf.append("\n")
        elif node.tag == _TAB:
            parent = node.getparent()
            if parent is not None and parent.tag == _R:
                buf.append("\t")
    return "".join(buf)


def _cell_text(tc: _XmlElement) -> str:
    paras = tc.findall(_P)
    if paras:
        return "\n".join(_para_text(para) for para in paras).strip()
    return "".join(node.text or "" for node in tc.iter(_T)).strip()


def _grid_before(tr: _XmlElement) -> int:
    node = tr.find(f"{_TR_PR}/{_GRID_BEFORE}")
    value = node.get(_VAL) if node is not None else None
    return int(value) if value is not None and value.isdigit() else 0


def _expand_row(tr: _XmlElement, ncols: int) -> tuple[list[str], list[bool]]:
    vals = [""] * ncols
    primary = [False] * ncols
    ci = _grid_before(tr)
    for tc in tr.findall(_TC):
        span = 1
        tc_pr = tc.find(_TC_PR)
        gs = tc_pr.find(_GRID_SPAN) if tc_pr is not None else None
        raw_span = gs.get(_VAL) if gs is not None else None
        if raw_span is not None and raw_span.isdigit():
            span = int(raw_span)
        txt = _cell_text(tc)
        for offset in range(span):
            if ci < ncols:
                vals[ci] = txt
                primary[ci] = offset == 0
                ci += 1
    return vals, primary


def _table_xml(table: DocxTable) -> _XmlElement:
    tbl: _XmlElement = table._tbl  # noqa: SLF001
    return tbl


def content_signature(rows: Sequence[Sequence[str]]) -> tuple[tuple[str, ...], ...]:
    """Build normalized table signature stripping whitespace, placeholders, and caption prefixes."""

    def clean(value: str) -> str:
        stripped = _SIG_TOKEN_RE.sub("", value)
        compact = re.sub(r"\s+", "", stripped)
        return _SIG_CAPTION_RE.sub("", compact)

    result: list[tuple[str, ...]] = []
    for row in rows:
        cells = tuple(c for val in row if (c := clean(val)))
        if cells:
            result.append(cells)
    return tuple(result)


def _tbl_content_signature(tbl: _XmlElement) -> tuple[tuple[str, ...], ...]:
    grid = tbl.find(_TBL_GRID)
    if grid is None:
        return ()
    ncols = len(grid.findall(_GRID_COL))
    rows: list[list[str]] = []
    for tr in tbl.findall(_TR):
        vals, primary = _expand_row(tr, ncols)
        rows.append([val for val, is_p in zip(vals, primary, strict=True) if is_p])
    return content_signature(rows)


def table_content_signature(table: DocxTable) -> tuple[tuple[str, ...], ...]:
    """Compute `content_signature` directly from a `python-docx` table's XML."""
    return _tbl_content_signature(_table_xml(table))


def _tbl_head_has_keyword(tbl: _XmlElement, keyword: str, head_rows: int = 3) -> bool:
    rows = tbl.findall(_TR)[:head_rows]
    return any(keyword in _cell_text(tc) for tr in rows for tc in tr.findall(_TC))


def find_valuation_table_element(
    tables: Sequence[_XmlElement],
    *,
    keyword: str = "估值表",
    require_keyword: bool = False,
    signature: tuple[tuple[str, ...], ...] | None = None,
) -> _XmlElement | None:
    """Locate the matching valuation `<w:tbl>` element from a sequence of table elements."""
    matches = [tbl for tbl in tables if _tbl_head_has_keyword(tbl, keyword)]
    if require_keyword:
        if signature is not None:
            matches = [
                tbl for tbl in matches if _tbl_content_signature(tbl) == signature
            ]
        return matches[0] if len(matches) == 1 else None
    if matches:
        return matches[0]
    return max(tables, key=lambda tbl: len(tbl.findall(_TR)), default=None)


def find_valuation_table(
    doc: DocxDocument,
    *,
    keyword: str = "估值表",
    require_keyword: bool = False,
    signature: tuple[tuple[str, ...], ...] | None = None,
) -> DocxTable | None:
    """Locate the valuation table in `doc` using direct XML inspection.

    When `require_keyword=True`, returns the table only if a unique table matches
    both `keyword` (in its top 3 rows) and optional `signature`; otherwise returns None.
    """
    pairs = [(_table_xml(table), table) for table in doc.tables]
    found = find_valuation_table_element(
        [tbl for tbl, _ in pairs],
        keyword=keyword,
        require_keyword=require_keyword,
        signature=signature,
    )
    if found is None:
        return None
    return next((table for tbl, table in pairs if tbl is found), None)


def _primary_text(vals: list[str], primary: list[bool]) -> str:
    return "".join(val for val, is_p in zip(vals, primary, strict=True) if val and is_p)


def _is_caption_row(nonempty: list[str]) -> bool:
    return any(CAPTION_RE.match(c) or "估值表" in c for c in nonempty)


def _classify_header_or_body(
    vals: list[str],
    primary: list[bool],
    nonempty: list[str],
) -> _RowKind:
    first_primary = next(
        (val for val, is_p in zip(vals, primary, strict=True) if is_p),
        "",
    )
    if first_primary == "代码":
        return _RowKind.GROUP_HEADER
    if vals and vals[0] == "" and all(YEAR_RE.match(c) for c in nonempty):
        return _RowKind.YEAR_HEADER
    if len(set(nonempty)) == 1:
        return _RowKind.SECTION
    return _RowKind.DATA


def _classify_row(
    vals: list[str],
    primary: list[bool],
    notes_re: re.Pattern[str],
    *,
    title_found: bool,
) -> _RowKind:
    nonempty = [val for val in vals if val != ""]
    if not nonempty:
        return _RowKind.EMPTY
    if not title_found and _is_caption_row(nonempty):
        return _RowKind.CAPTION
    if any(notes_re.search(c) for c in nonempty):
        return _RowKind.NOTE
    return _classify_header_or_body(vals, primary, nonempty)


@dataclass(slots=True)
class _RowAccumulator:
    title: str = ""
    notes: list[str] = field(default_factory=list)
    group_header: list[str] | None = None
    year_header: tuple[list[str], list[bool]] | None = None
    body_rows: list[tuple[str, str] | tuple[str, list[str], list[bool]]] = field(
        default_factory=list
    )

    def add(self, kind: _RowKind, vals: list[str], primary: list[bool]) -> None:
        if kind is _RowKind.CAPTION:
            self.title = _primary_text(vals, primary)
        elif kind is _RowKind.NOTE:
            note = _primary_text(vals, primary)
            if note:
                self.notes.append(note)
        elif kind is _RowKind.GROUP_HEADER:
            self.group_header = vals
        elif kind is _RowKind.YEAR_HEADER:
            self.year_header = (vals, primary)
        elif kind is _RowKind.SECTION:
            self.body_rows.append(("section", next(c for c in vals if c != "")))
        elif kind is _RowKind.DATA:
            self.body_rows.append(("data", vals, primary))


def _collect_rows(
    raw: list[tuple[list[str], list[bool]]],
    notes_re: re.Pattern[str],
) -> _CollectedRows:
    acc = _RowAccumulator()
    for vals, primary in raw:
        kind = _classify_row(vals, primary, notes_re, title_found=bool(acc.title))
        acc.add(kind, vals, primary)
    return _CollectedRows(
        acc.title, acc.notes, acc.group_header, acc.year_header, acc.body_rows
    )


def _logical_columns(
    body_rows: list[tuple[str, str] | tuple[str, list[str], list[bool]]],
    ncols: int,
) -> list[int]:
    data_primaries = [item[2] for item in body_rows if len(item) == 3]
    keep = [c for c in range(ncols) if any(c < len(p) and p[c] for p in data_primaries)]
    if not keep:
        keep = list(range(ncols))
    if len(keep) != 11:
        raise ValueError(
            f"valuation table has {len(keep)} logical columns; expected 11"
        )
    return keep


def _project(vals: list[str], keep: list[int], ncols: int) -> tuple[str, ...]:
    padded = list(vals) + [""] * (ncols - len(vals))
    return tuple(padded[c] for c in keep)


def _validate_group_header(gh: tuple[str, ...]) -> None:
    required = (0, 1, 2, 3, 4, 7, 10)
    if (
        any(not gh[c].strip() for c in required)
        or len(set(gh[4:7])) != 1
        or len(set(gh[7:10])) != 1
    ):
        raise ValueError("valuation table group header is incomplete or misaligned")


def _year_columns_aligned(cols: list[int], keep: list[int]) -> bool:
    if len(cols) != 6:
        return False
    return (
        cols[0] == keep[4]
        and cols[2] < keep[7]
        and cols[3] == keep[7]
        and cols[5] < keep[10]
    )


def _year_values_valid(years: list[str]) -> bool:
    return (
        all(YEAR_RE.match(y) for y in years)
        and years[:3] == years[3:]
        and len(set(years[:3])) == 3
    )


def _extract_year_labels(
    vals: list[str],
    primary: list[bool],
    keep: list[int],
) -> tuple[str, ...]:
    if any(vals[c].strip() for c in keep[:4]):
        raise ValueError("valuation table year header is incomplete or misaligned")
    year_cells = [
        (col, c.strip())
        for col, (c, is_p) in enumerate(zip(vals, primary, strict=True))
        if is_p and c.strip()
    ]
    years = [text for _, text in year_cells]
    cols = [col for col, _ in year_cells]
    if not _year_columns_aligned(cols, keep) or not _year_values_valid(years):
        raise ValueError("valuation table year header is incomplete or misaligned")
    return tuple(years[:3])


def _assemble_sections(
    body_rows: list[tuple[str, str] | tuple[str, list[str], list[bool]]],
    keep: list[int],
    ncols: int,
) -> tuple[tuple[str | None, tuple[tuple[str, ...], ...]], ...]:
    sections: list[tuple[str | None, tuple[tuple[str, ...], ...]]] = []
    cur_name: str | None = None
    cur_rows: list[tuple[str, ...]] = []
    for item in body_rows:
        if len(item) == 2:
            if cur_name is not None or cur_rows:
                sections.append((cur_name, tuple(cur_rows)))
            cur_name, cur_rows = item[1], []
        else:
            cur_rows.append(_project(item[1], keep, ncols))
    if cur_name is not None or cur_rows:
        sections.append((cur_name, tuple(cur_rows)))
    return tuple(sections)


def parse_valuation_table_element(
    tbl: _XmlElement,
    *,
    notes_re: re.Pattern[str] | None = None,
) -> ValuationData:
    """Parse an 11-column valuation `<w:tbl>` XML element into immutable `ValuationData`."""
    grid = tbl.find(_TBL_GRID)
    if grid is None:
        raise ValueError("valuation table grid not found")
    ncols = len(grid.findall(_GRID_COL))
    raw = [_expand_row(tr, ncols) for tr in tbl.findall(_TR)]
    collected = _collect_rows(raw, SOURCE_RE if notes_re is None else notes_re)
    keep = _logical_columns(collected.body_rows, ncols)
    if not collected.title:
        raise ValueError("valuation table caption not found")
    if collected.group_header is None:
        raise ValueError("valuation table group header not found")
    if collected.year_header is None:
        raise ValueError("valuation table year header not found")
    gh = _project(collected.group_header, keep, ncols)
    _validate_group_header(gh)
    years = _extract_year_labels(*collected.year_header, keep)
    return ValuationData(
        title=collected.title,
        group_header=gh,
        year_labels=years,
        sections=_assemble_sections(collected.body_rows, keep, ncols),
        notes=tuple(collected.notes),
        ncols=len(keep),
    )


def parse_valuation_table(
    table: DocxTable,
    *,
    notes_re: re.Pattern[str] | None = None,
) -> ValuationData:
    """Parse an 11-column valuation `DocxTable` into immutable `ValuationData`.

    Raises `ValueError` if caption, headers, years, or column count do not match.
    """
    return parse_valuation_table_element(_table_xml(table), notes_re=notes_re)


def extract_valuation_from_docx(
    docx_path: Path,
    *,
    keyword: str = "估值表",
    signature: tuple[tuple[str, ...], ...] | None = None,
    notes_re: re.Pattern[str] | None = None,
) -> ValuationData | None:
    """Read `word/document.xml` via bounded ZIP guard and parse the unique valuation table."""
    with open_bounded_zip(docx_path) as archive:
        doc_bytes = read_bounded_member(archive, "word/document.xml")
    if doc_bytes is None:
        return None
    root: _XmlElement = parse_xml(doc_bytes)
    body = root.find(_W_BODY)
    if body is None:
        return None
    table = find_valuation_table_element(
        body.findall(_W_TBL),
        keyword=keyword,
        require_keyword=True,
        signature=signature,
    )
    if table is None:
        return None
    return parse_valuation_table_element(table, notes_re=notes_re)
