"""Pure platform-independent summary inline and block HTML renderers."""

from __future__ import annotations

import html
import re
from collections.abc import Mapping, Sequence

from report_to_wechat.domain.titles import strip_stock_ticker

_BULLET_SINGLE_CHAR_RE = re.compile(r"[\u25A0\u25AA\u25CF\u2022\u2027\u00B7\-\*]")
_EMPTY_INLINE_RE = re.compile(r"(?:<strong>\s*</strong>|<u>\s*</u>)")
_NESTED_STRONG_RE = re.compile(r"<strong><strong>(.*?)</strong></strong>")
_NESTED_UNDERLINE_RE = re.compile(r"<u><u>(.*?)</u></u>")

FormatKey = tuple[bool, bool]
FormatLeaf = tuple[str, FormatKey]


def cover_summary_span(lines: Sequence[tuple[str, bool]]) -> tuple[int, int] | None:
    """Return half-open summary bounds in nonblank (text, list item) pairs."""
    if not lines:
        return None
    first = lines[0][0]
    if first in {"【主要问题】", "【调研问题】"}:
        if len(lines) > 1 and all(numbered for _, numbered in lines[1:]):
            return 0, len(lines)
        return None
    if first == "[Table_Main]":
        return _company_profile_span([text for text, _ in lines])
    if _is_stock_cover(lines):
        return 2, len(lines)
    return None


def _is_stock_cover(lines: Sequence[tuple[str, bool]]) -> bool:
    first = lines[0][0]
    return (
        len(lines) >= 4
        and strip_stock_ticker(first) != first
        and not lines[1][1]
        and (not lines[2][1] or lines[2][0].startswith("\uf06e"))
        and lines[-1][0].lstrip("\uf06e \t").startswith(("风险提示：", "风险提示:"))
    )


def _company_profile_span(texts: list[str]) -> tuple[int, int] | None:
    if "[Table_FinanceInfo]" not in texts or "公司简介" not in texts:
        return None
    start = texts.index("公司简介")
    end = next(
        (i for i in range(start + 1, len(texts)) if texts[i].startswith("一、")),
        len(texts),
    )
    return (start, end) if end > start + 1 else None


def ascii_minus_is_content_prefix(text: str) -> bool:
    """Return True when a leading `-` is part of content (e.g. `-5%`) rather than a bullet."""
    match = re.match(r"^\s*-", text)
    return bool(match and (match.end() == len(text) or not text[match.end()].isspace()))


def wrap_run(text: str, *, bold: bool, underline: bool) -> str:
    """Wrap escaped inline text with `<strong>` / `<u>` tags as needed."""
    if not text:
        return ""
    if bold and underline:
        return f"<strong><u>{text}</u></strong>"
    if bold:
        return f"<strong>{text}</strong>"
    if underline:
        return f"<u>{text}</u>"
    return text


def cleanup_inline_html(html_text: str, re_space: re.Pattern[str]) -> str:
    """Normalize whitespace and collapse empty/nested bold and underline tags."""
    cleaned = re_space.sub(" ", html_text)
    cleaned = _EMPTY_INLINE_RE.sub("", cleaned)
    cleaned = _NESTED_STRONG_RE.sub(r"<strong>\1</strong>", cleaned)
    cleaned = _NESTED_UNDERLINE_RE.sub(r"<u>\1</u>", cleaned)
    return cleaned.strip()


def leading_bullet_prefix_length(
    text: str,
    bullet_re: re.Pattern[str] | None = None,
) -> int:
    """Return length of leading whitespace/bullet chars, stopping before a content `-` (e.g. `-5%`)."""
    pos = 0
    length = len(text)
    while pos < length:
        if text[pos].isspace() or text[pos] == "\uf06e":
            pos += 1
            continue
        rest = text[pos:]
        if ascii_minus_is_content_prefix(rest):
            break
        if bullet_re is not None:
            if not bullet_re.match(text[pos : pos + 1]):
                break
        elif not _BULLET_SINGLE_CHAR_RE.match(text[pos : pos + 1]):
            break
        pos += 1
    return pos


def inline_skip_count(
    raw_text: str,
    re_leading_marker: re.Pattern[str],
    *,
    strip_leading_markers: bool,
    is_bullet: bool,
) -> int:
    """Compute how many leading characters (markers/bullets) to skip during inline rendering."""
    stripped = raw_text.replace("\r", "").replace("\x07", "").replace("\x0b", "")
    skip_count = 0
    if strip_leading_markers:
        marker_match = re_leading_marker.match(stripped)
        if marker_match:
            skip_count = len(marker_match.group(0))
    if is_bullet:
        skip_count += leading_bullet_prefix_length(stripped[skip_count:])
    return skip_count


def format_leaves_to_html(
    leaves: Sequence[FormatLeaf],
    remaining_skip: int,
) -> str:
    """Merge consecutive format-compatible leaves and emit escaped HTML."""
    parts: list[str] = []
    current_key: FormatKey | None = None
    current_buf: list[str] = []
    for raw_txt, key in leaves:
        txt = raw_txt.replace("\r", "").replace("\x07", "").replace("\x0b", "")
        txt = txt.replace("\t", " ").replace("\xa0", " ")
        if not txt:
            continue
        if remaining_skip > 0:
            if len(txt) <= remaining_skip:
                remaining_skip -= len(txt)
                continue
            txt = txt[remaining_skip:]
            remaining_skip = 0
        if current_key is None:
            current_key = key
        if key != current_key:
            parts.append(
                wrap_run(
                    "".join(current_buf),
                    bold=current_key[0],
                    underline=current_key[1],
                )
            )
            current_buf = []
            current_key = key
        current_buf.append(html.escape(txt))
    if current_buf and current_key is not None:
        parts.append(
            wrap_run(
                "".join(current_buf),
                bold=current_key[0],
                underline=current_key[1],
            )
        )
    return "".join(parts)


def render_heading_spacer_html(style_cfg: Mapping[str, object]) -> str:
    """Render the blank spacer paragraph placed before a summary subheading."""
    margin = style_cfg.get("heading_spacer_margin_css", "0")
    indent = style_cfg.get("heading_spacer_text_indent_css", "0")
    align = style_cfg.get("heading_spacer_text_align", "left")
    return (
        f'<p style="margin:{margin}; text-indent:{indent}; '
        f'text-align:{align};"><br/></p>'
    )


def render_subheading_html(style_cfg: Mapping[str, object], inner_html: str) -> str:
    """Render a summary blue pill subheading paragraph."""
    s = style_cfg
    return (
        '<p style="margin:{mt}em {mr} {mb}em {ml}; text-indent:{ti}; '
        'text-align:{ta}; line-height:{lh};">'
        '<span style="display:inline-block; max-width:100%; vertical-align:top; '
        "padding:{pv}em {ph}em; font-family:{ff}; font-size:{fs}px; "
        "font-weight:{fw}; line-height:{lh}; color:{tc}; background:{bg}; "
        "border-radius:{br}px; white-space:normal; text-align:{ta}; "
        'word-break:break-word; overflow-wrap:break-word; box-sizing:border-box;">'
        "{inner}</span></p>"
    ).format(
        mt=s.get("subheading_margin_top_em", 1.15),
        mr=s.get("subheading_margin_right_css", "0"),
        mb=s.get("subheading_margin_bottom_em", 0.55),
        ml=s.get("subheading_margin_left_css", "0"),
        ti=s.get("subheading_text_indent_css", "0"),
        ta=s.get("subheading_text_align", "left"),
        lh=s["subheading_line_height"],
        pv=s["subheading_padding_vertical_em"],
        ph=s["subheading_padding_horizontal_em"],
        ff=s["subheading_font_family"],
        fs=s["subheading_font_size_px"],
        fw=s.get("subheading_font_weight", 700),
        tc=s["subheading_text_color"],
        bg=s["subheading_bg_color"],
        br=s["subheading_border_radius_px"],
        inner=inner_html,
    )


def render_bullet_item_html(style_cfg: Mapping[str, object], inner_html: str) -> str:
    """Render one `<li>` bullet item for a summary list."""
    s = style_cfg
    return (
        '<li style="margin-top:{mt}px;">'
        '<p style="margin:{pm}; text-indent:{pti}; text-align:{pta}; '
        'line-height:{lh};">{inner}</p>'
        "</li>"
    ).format(
        mt=s["bullet_item_margin_top_px"],
        pm=s.get("bullet_paragraph_margin_css", "0"),
        pti=s.get("bullet_paragraph_text_indent_css", "0"),
        pta=s.get("bullet_paragraph_text_align", "left"),
        lh=s["bullet_line_height"],
        inner=inner_html,
    )


def render_bullet_list_html(
    style_cfg: Mapping[str, object],
    li_blocks: Sequence[str],
) -> str:
    """Wrap bullet items inside the WeChat-compliant `<ul>` container."""
    s = style_cfg
    return (
        '<ul class="list-paddingleft-2" '
        'style="list-style-type:{lst}; margin:{mt} {mr} {mb}em {ml}; '
        'padding-left:{pl}em;">{items}</ul>'
    ).format(
        lst=s.get("bullet_list_style_type", "square"),
        mt=s.get("bullet_list_margin_top_css", "0"),
        mr=s.get("bullet_list_margin_right_css", "0"),
        mb=s["bullet_list_margin_bottom_em"],
        ml=s.get("bullet_list_margin_left_css", "0"),
        pl=s["bullet_list_padding_left_em"],
        items="".join(li_blocks),
    )


def wrap_summary_document(out_cfg: Mapping[str, object], body_html: str) -> str:
    """Wrap rendered summary body blocks into the standalone summary HTML document."""
    out = out_cfg
    return (
        '<!DOCTYPE html>\n<html lang="zh-CN">\n<head>\n'
        '<meta charset="utf-8" />\n'
        '<meta name="viewport" content="width=device-width, initial-scale=1" />\n'
        "<title>summary_extract_output</title>\n<style>\nbody {\n"
        f"    margin: {out.get('page_margin_css', '24px auto')};\n"
        f"    padding: {out.get('page_padding_css', '0 20px')};\n"
        f"    max-width: {out.get('page_max_width_px', 860)}px;\n"
        f"    background: {out.get('page_background_color', '#ffffff')};\n"
        f"    color: {out.get('page_text_color', '#000000')};\n"
        f"    font-family: {out['font_family']};\n"
        f"    font-size: {out['font_size_px']}px;\n"
        f"    line-height: {out['line_height']};\n"
        "    text-align: left;\n"
        "    word-break: break-word;\n}\np {\n"
        f"    margin: {out.get('paragraph_margin_top_css', '0')} "
        f"{out.get('paragraph_margin_right_css', '0')} "
        f"{out['paragraph_margin_bottom_em']}em "
        f"{out.get('paragraph_margin_left_css', '0')};\n"
        f"    text-indent: {out['first_line_indent_em']}em;\n}}\nstrong {{\n"
        f"    font-weight: {out.get('inline_bold_font_weight', 700)};\n}}\nu {{\n"
        f"    text-decoration: {out.get('inline_underline_text_decoration', 'underline')};\n"
        f"    text-underline-offset: {out.get('inline_underline_offset_em', 0.08)}em;\n"
        "}\n</style>\n</head>\n<body>\n"
        f"{body_html}\n</body>\n</html>\n"
    )
