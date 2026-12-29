"""OOXML style, toggle-bold, underline, numbering, and geometry resolver."""

from __future__ import annotations

from dataclasses import dataclass
from xml.etree import ElementTree as ET

from report_to_wechat.adapters.ooxml.docx_captions import (
    parse_ooxml_bool,
    w_tag,
    w_val,
)

_TRUE_DEFAULT_VALUES: frozenset[str] = frozenset(("1", "true", "on"))
_LEFT_ALIGN_VALUES: frozenset[str] = frozenset(("", "left", "start"))
_TWIPS_ONE_PT = 20
_MAX_STYLE_DEPTH = 25


@dataclass(frozen=True, slots=True)
class _StyleDef:
    based_on: str | None
    bold: bool | None
    underline: bool | None
    num_id: str | None
    ilvl: str | None
    jc: str | None
    left_indent_twips: int | None
    first_indent_twips: int | None


def parse_toggle_bool(element: ET.Element | None, ns: str) -> bool | None:
    """Parse an OOXML toggle element (`<w:b/>`, `<w:b w:val="0"/>`) into `bool | None`."""
    return parse_ooxml_bool(element, ns)


def parse_underline_bool(element: ET.Element | None, ns: str) -> bool | None:
    """Parse an OOXML `<w:u w:val="..."/>` element into `bool | None` (omitted `w:val` inherits)."""
    if element is None:
        return None
    raw = element.get(w_tag("val", ns))
    if raw is None:
        return None
    val = raw.strip().lower()
    if not val:
        return None
    return val != "none"


def _parse_twips_attr(element: ET.Element | None, attr: str, ns: str) -> int | None:
    if element is None:
        return None
    raw = element.get(w_tag(attr, ns))
    if raw is None or not raw.strip():
        return None
    try:
        return int(float(raw))
    except ValueError:
        return None


def _parse_indent_twips(
    ppr: ET.Element | None, ns: str
) -> tuple[int | None, int | None]:
    if ppr is None:
        return None, None
    ind = ppr.find(w_tag("ind", ns))
    if ind is None:
        return None, None
    left = _parse_twips_attr(ind, "left", ns)
    if left is None:
        left = _parse_twips_attr(ind, "start", ns)
    first = _parse_twips_attr(ind, "firstLine", ns)
    if first is None:
        hanging = _parse_twips_attr(ind, "hanging", ns)
        first = -hanging if hanging is not None else None
    return left, first


def _parse_style_def(style: ET.Element, ns: str) -> _StyleDef:
    ppr = style.find(w_tag("pPr", ns))
    rpr = style.find(w_tag("rPr", ns))
    num_pr = ppr.find(w_tag("numPr", ns)) if ppr is not None else None
    left, first = _parse_indent_twips(ppr, ns)
    return _StyleDef(
        based_on=w_val(style, w_tag("basedOn", ns), ns),
        bold=parse_toggle_bool(
            rpr.find(w_tag("b", ns)) if rpr is not None else None, ns
        ),
        underline=parse_underline_bool(
            rpr.find(w_tag("u", ns)) if rpr is not None else None, ns
        ),
        num_id=w_val(num_pr, w_tag("numId", ns), ns),
        ilvl=w_val(num_pr, w_tag("ilvl", ns), ns),
        jc=w_val(ppr, w_tag("jc", ns), ns),
        left_indent_twips=left,
        first_indent_twips=first,
    )


def _xor_category_toggle(*, base: bool, category_bold: bool | None) -> bool:
    """Combine a resolved style category's toggle bold via ECMA-376 §17.7.3 XOR."""
    return (not base) if category_bold is True else base


def _chain_effective_run_props(
    chain: list[tuple[str, _StyleDef]],
) -> tuple[bool | None, bool | None]:
    """Resolve nearest explicit `(bold, underline)` within one `basedOn` chain."""
    bold: bool | None = None
    underline: bool | None = None
    for _, defn in chain:
        if defn.bold is not None:
            bold = defn.bold
        if defn.underline is not None:
            underline = defn.underline
    return bold, underline


class DocxStyleResolver:
    """Resolve Word bold/underline inheritance, list numbering, and paragraph geometry."""

    def __init__(
        self,
        doc_ns: str,
        styles: tuple[ET.Element, str] | None,
        numbering: tuple[ET.Element, str] | None,
    ) -> None:
        self._doc_ns = doc_ns
        self._default_bold = False
        self._default_underline = False
        self._default_jc = "left"
        self._default_left = 0
        self._default_first = 0
        self._default_pstyle: str | None = None
        self._default_tblstyle: str | None = None
        self._pstyles: dict[str, _StyleDef] = {}
        self._rstyles: dict[str, _StyleDef] = {}
        self._tblstyles: dict[str, _StyleDef] = {}
        self._num_abstract: dict[str, str] = {}
        self._abstract_fmt: dict[tuple[str, str], str] = {}
        self._num_override_fmt: dict[tuple[str, str], str] = {}
        self._pstyle_to_abs_lvl: dict[str, tuple[str, str]] = {}
        self._abs_to_num_ids: dict[str, list[str]] = {}
        if styles is not None:
            self._load_styles(*styles)
        if numbering is not None:
            self._load_numbering(*numbering)

    def _register_style(
        self,
        sid: str,
        stype: str,
        parsed: _StyleDef,
        *,
        is_default: bool,
    ) -> None:
        if stype == "paragraph":
            self._pstyles[sid] = parsed
            if is_default:
                self._default_pstyle = sid
        elif stype == "character":
            self._rstyles[sid] = parsed
        elif stype == "table":
            self._tblstyles[sid] = parsed
            if is_default:
                self._default_tblstyle = sid

    def _load_styles(self, root: ET.Element, ns: str) -> None:
        doc_def = root.find(w_tag("docDefaults", ns))
        if doc_def is not None:
            self._load_doc_defaults(doc_def, ns)
        type_attr = w_tag("type", ns)
        id_attr = w_tag("styleId", ns)
        default_attr = w_tag("default", ns)
        for style in root.findall(w_tag("style", ns)):
            sid = style.get(id_attr)
            if not sid:
                continue
            stype = (style.get(type_attr) or "paragraph").strip().lower()
            is_default = (style.get(default_attr) or "").strip().lower() in (
                _TRUE_DEFAULT_VALUES
            )
            self._register_style(
                sid, stype, _parse_style_def(style, ns), is_default=is_default
            )

    def _load_doc_defaults(self, doc_def: ET.Element, ns: str) -> None:
        rpr = doc_def.find(f"{w_tag('rPrDefault', ns)}/{w_tag('rPr', ns)}")
        if rpr is not None:
            bold = parse_toggle_bool(rpr.find(w_tag("b", ns)), ns)
            underline = parse_underline_bool(rpr.find(w_tag("u", ns)), ns)
            self._default_bold = bool(bold)
            self._default_underline = bool(underline)
        ppr = doc_def.find(f"{w_tag('pPrDefault', ns)}/{w_tag('pPr', ns)}")
        if ppr is not None:
            jc = w_val(ppr, w_tag("jc", ns), ns)
            if jc is not None:
                self._default_jc = jc.strip().lower()
            left, first = _parse_indent_twips(ppr, ns)
            self._default_left = left or 0
            self._default_first = first or 0

    def _load_numbering(self, root: ET.Element, ns: str) -> None:
        for abstract in root.findall(w_tag("abstractNum", ns)):
            abs_id = abstract.get(w_tag("abstractNumId", ns))
            if not abs_id:
                continue
            self._load_abstract_levels(abstract, abs_id, ns)
        for num in root.findall(w_tag("num", ns)):
            self._load_num_instance(num, ns)

    def _load_abstract_levels(self, abstract: ET.Element, abs_id: str, ns: str) -> None:
        for lvl in abstract.findall(w_tag("lvl", ns)):
            ilvl = lvl.get(w_tag("ilvl", ns)) or "0"
            fmt = (w_val(lvl, w_tag("numFmt", ns), ns) or "").strip().lower()
            self._abstract_fmt[(abs_id, ilvl)] = fmt
            linked_pstyle = w_val(lvl, w_tag("pStyle", ns), ns)
            if linked_pstyle:
                self._pstyle_to_abs_lvl[linked_pstyle] = (abs_id, ilvl)

    def _load_num_instance(self, num: ET.Element, ns: str) -> None:
        num_id = num.get(w_tag("numId", ns))
        abs_id = w_val(num, w_tag("abstractNumId", ns), ns)
        if not (num_id and abs_id):
            return
        self._num_abstract[num_id] = abs_id
        self._abs_to_num_ids.setdefault(abs_id, []).append(num_id)
        for override in num.findall(w_tag("lvlOverride", ns)):
            ilvl = override.get(w_tag("ilvl", ns))
            lvl = override.find(w_tag("lvl", ns))
            if ilvl is None or lvl is None:
                continue
            fmt = (w_val(lvl, w_tag("numFmt", ns), ns) or "").strip().lower()
            self._num_override_fmt[(num_id, ilvl)] = fmt

    def _style_chain(
        self, table: dict[str, _StyleDef], style_id: str | None
    ) -> list[tuple[str, _StyleDef]]:
        chain: list[tuple[str, _StyleDef]] = []
        seen: set[str] = set()
        current = style_id
        while current and current not in seen and len(chain) < _MAX_STYLE_DEPTH:
            seen.add(current)
            defn = table.get(current)
            if defn is None:
                break
            chain.append((current, defn))
            current = defn.based_on
        chain.reverse()
        return chain

    def paragraph_style_id(self, paragraph: ET.Element) -> str | None:
        """Return explicit `<w:pStyle>` id for `paragraph`, falling back to default style."""
        ns = self._doc_ns
        ppr = paragraph.find(w_tag("pPr", ns))
        sid = w_val(ppr, w_tag("pStyle", ns), ns)
        return sid if sid else self._default_pstyle

    def paragraph_run_base(
        self,
        paragraph: ET.Element,
        *,
        tbl_style_id: str | None = None,
        in_table: bool = False,
    ) -> tuple[bool, bool]:
        """Resolve `(bold, underline)` inherited by runs from `docDefaults` + `tableStyle` + `pStyle`."""
        bold = self._default_bold
        underline = self._default_underline
        eff_tbl = tbl_style_id or (self._default_tblstyle if in_table else None)
        if eff_tbl:
            tbl_b, tbl_u = _chain_effective_run_props(
                self._style_chain(self._tblstyles, eff_tbl)
            )
            bold = _xor_category_toggle(base=bold, category_bold=tbl_b)
            if tbl_u is not None:
                underline = tbl_u
        p_b, p_u = _chain_effective_run_props(
            self._style_chain(self._pstyles, self.paragraph_style_id(paragraph))
        )
        bold = _xor_category_toggle(base=bold, category_bold=p_b)
        if p_u is not None:
            underline = p_u
        return bold, underline

    def resolve_run_format(
        self,
        rpr: ET.Element | None,
        para_base: tuple[bool, bool],
    ) -> tuple[bool, bool]:
        """Resolve effective `(bold, underline)` for one `<w:r>` under ECMA-376 §17.7.3.

        Each style category (`docDefaults`, `tableStyle`, `pStyle`, `rStyle`) resolves
        the nearest explicit value in its own `basedOn` chain and XORs toggle bold across
        categories, while direct `<w:rPr><w:b>` overrides absolutely. `<w:bCs>` is ignored.
        """
        ns = self._doc_ns
        bold, underline = para_base
        if rpr is None:
            return bold, underline
        rstyle_id = w_val(rpr, w_tag("rStyle", ns), ns)
        r_b, r_u = _chain_effective_run_props(
            self._style_chain(self._rstyles, rstyle_id)
        )
        bold = _xor_category_toggle(base=bold, category_bold=r_b)
        if r_u is not None:
            underline = r_u
        direct_bold = parse_toggle_bool(rpr.find(w_tag("b", ns)), ns)
        if direct_bold is not None:
            bold = direct_bold
        direct_under = parse_underline_bool(rpr.find(w_tag("u", ns)), ns)
        if direct_under is not None:
            underline = direct_under
        return bold, underline

    def _num_fmt_is_active(self, num_id: str, ilvl: str) -> bool:
        if (num_id, ilvl) in self._num_override_fmt:
            return self._num_override_fmt[(num_id, ilvl)] != "none"
        abs_id = self._num_abstract.get(num_id)
        if abs_id is None:
            return True
        return self._abstract_fmt.get((abs_id, ilvl), "") != "none"

    def _linked_abs_is_active(self, abs_id: str, ilvl: str) -> bool:
        num_ids = self._abs_to_num_ids.get(abs_id, ())
        if len(num_ids) == 1 and (num_ids[0], ilvl) in self._num_override_fmt:
            return self._num_override_fmt[(num_ids[0], ilvl)] != "none"
        return self._abstract_fmt.get((abs_id, ilvl), "") != "none"

    def _style_chain_has_numbering(
        self, paragraph: ET.Element, direct_ilvl: str | None
    ) -> bool:
        ilvl = direct_ilvl
        for sid, defn in reversed(
            self._style_chain(self._pstyles, self.paragraph_style_id(paragraph))
        ):
            if defn.num_id is not None:
                eff_lvl = ilvl if ilvl is not None else (defn.ilvl or "0")
                return defn.num_id != "0" and self._num_fmt_is_active(
                    defn.num_id, eff_lvl
                )
            if ilvl is None and defn.ilvl is not None:
                ilvl = defn.ilvl
            if sid in self._pstyle_to_abs_lvl:
                abs_id, linked_lvl = self._pstyle_to_abs_lvl[sid]
                return self._linked_abs_is_active(abs_id, linked_lvl)
        return False

    def paragraph_has_list_numbering(self, paragraph: ET.Element) -> bool:
        """Return True when `paragraph` inherits a non-zero active Word list `numPr`."""
        ns = self._doc_ns
        ppr = paragraph.find(w_tag("pPr", ns))
        num_pr = ppr.find(w_tag("numPr", ns)) if ppr is not None else None
        num_id = w_val(num_pr, w_tag("numId", ns), ns)
        ilvl = w_val(num_pr, w_tag("ilvl", ns), ns)
        if num_id is not None:
            return num_id != "0" and self._num_fmt_is_active(num_id, ilvl or "0")
        return self._style_chain_has_numbering(paragraph, ilvl)

    def paragraph_heading_geometry(self, paragraph: ET.Element) -> tuple[bool, bool]:
        """Return `(is_left_aligned, has_no_indent)` matching COM heading geometry checks."""
        ns = self._doc_ns
        jc = self._default_jc
        left = self._default_left
        first = self._default_first
        for _, defn in self._style_chain(
            self._pstyles, self.paragraph_style_id(paragraph)
        ):
            if defn.jc is not None:
                jc = defn.jc.strip().lower()
            if defn.left_indent_twips is not None:
                left = defn.left_indent_twips
            if defn.first_indent_twips is not None:
                first = defn.first_indent_twips
        ppr = paragraph.find(w_tag("pPr", ns))
        direct_jc = w_val(ppr, w_tag("jc", ns), ns)
        if direct_jc is not None:
            jc = direct_jc.strip().lower()
        d_left, d_first = _parse_indent_twips(ppr, ns)
        if d_left is not None:
            left = d_left
        if d_first is not None:
            first = d_first
        return (
            jc in _LEFT_ALIGN_VALUES,
            abs(left) <= _TWIPS_ONE_PT and abs(first) <= _TWIPS_ONE_PT,
        )
